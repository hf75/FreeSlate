using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>The cells of a sheet, row by row with their formulas.</summary>
static partial class SheetPart
{
    const int ShortBlank = 12, ShortRk = 13, ShortError = 14, ShortBool = 15, ShortReal = 16, ShortSt = 17, ShortIsst = 18;

    /// <summary>A cell as it is written, once its formula is known.</summary>
    struct CellMarkup
    {
        public int Row, Column, Style, CellMeta, ValueMeta;
        public bool Phonetic, AlwaysCalc;
        public string? Type, Value;
    }

    /// <summary>The groups of formulas read so far, by their first cells: the numbers of shared ones, -1 for the others.</summary>
    sealed class Groups : Dictionary<(int Row, int Column), int>
    {
        /// <summary>How many shared formulas there are.</summary>
        public int Shared;

        /// <summary>The cells data tables fill, as far as the rows have not passed them.</summary>
        public readonly List<RangeRef> Tables = [];

        /// <summary>Whether a data table fills a cell.</summary>
        public bool Fill(int row, int column)
        {
            for (var i = Tables.Count - 1; i >= 0; i--)
            {
                if (Tables[i].LastRow < row)
                    Tables.RemoveAt(i);
                else if (Tables[i].Contains(row, column))
                    return true;
            }
            return false;
        }
    }

    /// <summary>Reads the rows and cells up to the end of the sheet's data.</summary>
    static void Cells(RecordReader reader, Markup xml, ExchangeContext context)
    {
        var depth = xml.Depth;
        xml.Start("sheetData");
        var (row, column) = (-1, -1);
        int cellMeta = 0, valueMeta = 0;
        int? descent = null;
        var groups = new Groups();
        // A cell whose record is followed by the one of its group, and the table of values that begins with the next cell.
        CellMarkup? first = null;
        string? table = null;
        while (reader.Read() && reader.Type != Brt.EndSheetData)
        {
            var type = reader.Type;
            var data = reader.Data;
            if (first is { } alone && type is not (Brt.ShrFmla or Brt.ArrFmla))
            {
                context.Diagnostics.Note(context.Part, "a formula refers to a group that is not there");
                Cell(xml, alone, null);
                first = null;
            }
            switch (type)
            {
                case Brt.ACBegin or Brt.ACEnd:
                    break;
                case Brt.RwDescent:
                    descent = data.U16();
                    break;
                case Brt.RowHdr:
                    xml.EndTo(depth + 1);
                    row = Row(xml, ref data, context.RowHeight, descent);
                    descent = null;
                    column = -1;
                    break;
                case Brt.CellMeta:
                    cellMeta = data.I32();
                    break;
                case Brt.ValueMeta:
                    valueMeta = data.I32();
                    break;
                case Brt.CellBlank or Brt.CellRk or Brt.CellError or Brt.CellBool or Brt.CellReal or Brt.CellSt or Brt.CellIsst or Brt.CellRString:
                case ShortBlank or ShortRk or ShortError or ShortBool or ShortReal or ShortSt or ShortIsst:
                case Brt.FmlaString or Brt.FmlaNum or Brt.FmlaBool or Brt.FmlaError:
                    if (row < 0)
                        throw new InvalidDataException("A cell stands outside a row.");
                    column = type is >= ShortBlank and <= ShortIsst ? column + 1 : data.I32();
                    if (column < 0 || column >= Grid.Columns)
                        throw new InvalidDataException("A cell stands outside the sheet's columns.");
                    var word = data.U32();
                    var cell = new CellMarkup
                    {
                        Row = row, Column = column, Style = (int)(word & 0xFFFFFF), Phonetic = (word & 0x1000000) != 0, CellMeta = cellMeta, ValueMeta = valueMeta,
                    };
                    cellMeta = valueMeta = 0;
                    if (Value(xml, ref data, type, ref cell, table, context, groups))
                        first = cell;
                    table = null;
                    break;
                case Brt.ShrFmla or Brt.ArrFmla:
                    if (first is not { } begins)
                    {
                        context.Diagnostics.Note(context.Part, "a formula group stands without its first cell");
                        break;
                    }
                    first = null;
                    Cell(xml, begins, Group(ref data, type, begins, context, groups));
                    break;
                case Brt.Table:
                    // It stands before the first of its cells (measured), which has its value alone.
                    table = Table(ref data, groups);
                    break;
                default:
                    context.Diagnostics.Skipped(context.Part, type);
                    break;
            }
        }
        if (first is { } last)
            Cell(xml, last, null);
        xml.EndTo(depth);
    }

    /// <summary>A row's start tag; returns its index.</summary>
    static int Row(Markup xml, ref Fields data, int defaultHeight, int? descent)
    {
        var row = data.I32();
        var style = data.U32();
        var height = data.U16();
        var thick = data.U8();
        var flags = data.U8();
        var more = data.U8();
        var count = data.U32();
        if (row < 0 || row >= Grid.Rows)
            throw new InvalidDataException("A row is out of the sheet.");
        if (count > 16 || count * 8 > (uint)data.Left)
            throw new InvalidDataException("A row's column spans are damaged.");
        var spans = new StringBuilder();
        for (var i = 0; i < count; i++)
        {
            var first = data.I32();
            var last = data.I32();
            if (spans.Length > 0)
                spans.Append(' ');
            spans.Append(CultureInfo.InvariantCulture, $"{first + 1}:{last + 1}");
        }
        var customHeight = (flags & 32) != 0;
        xml.Start("row").Attr("r", row + 1).Attr("spans", spans.Length > 0 ? spans.ToString() : null);
        if ((flags & 64) != 0)
            xml.Attr("s", style).Attr("customFormat", "1");
        if (customHeight || height != defaultHeight)
            xml.Attr("ht", height / 20.0);
        xml.Flag("hidden", (flags & 16) != 0).Flag("customHeight", customHeight).Attr("outlineLevel", flags & 7, 0).Flag("collapsed", (flags & 8) != 0)
            .Flag("thickTop", (thick & 1) != 0).Flag("thickBot", (thick & 2) != 0).Flag("ph", (more & 1) != 0);
        if (descent is { } d)
            xml.Attr("x14ac:dyDescent", Points(d));
        return row;
    }

    /// <summary>Writes a cell; true where it is the first of a group whose record follows, and not written yet.</summary>
    static bool Value(Markup xml, ref Fields data, int type, ref CellMarkup cell, string? table, ExchangeContext context, Groups groups)
    {
        switch (type)
        {
            case Brt.CellBlank or ShortBlank:
                break;
            case Brt.CellRk or ShortRk:
                cell.Value = Markup.Number(Rk(data.U32()));
                break;
            case Brt.CellError or ShortError:
                (cell.Type, cell.Value) = ("e", FormulaReader.Error(data.U8()));
                break;
            case Brt.CellBool or ShortBool:
                (cell.Type, cell.Value) = ("b", data.U8() != 0 ? "1" : "0");
                break;
            case Brt.CellReal or ShortReal:
                cell.Value = Markup.Number(data.F64());
                break;
            case Brt.CellIsst or ShortIsst:
                (cell.Type, cell.Value) = ("s", data.U32().ToString(CultureInfo.InvariantCulture));
                break;
            case Brt.CellSt or ShortSt when groups.Fill(cell.Row, cell.Column):
                // What a data table fills has its text by itself, as a formula has its result.
                (cell.Type, cell.Value) = ("str", data.Text());
                break;
            case Brt.CellSt or ShortSt or Brt.CellRString:
                cell.Type = "inlineStr";
                Start(xml, cell).Start("is");
                if (type == Brt.CellRString)
                    StringsPart.RichText(xml, ref data, context.RunFonts);
                else
                    xml.TextElement("t", data.Text());
                xml.End().End();
                return false;
            default:
                return Calculated(xml, ref data, type, ref cell, context, groups);
        }
        Cell(xml, cell, table);
        return false;
    }

    /// <summary>A cell with a formula: its value, whether it is always calculated, the formula or the group it belongs to.</summary>
    static bool Calculated(Markup xml, ref Fields data, int type, ref CellMarkup cell, ExchangeContext context, Groups groups)
    {
        (cell.Type, cell.Value) = type switch
        {
            Brt.FmlaString => ("str", data.Text()),
            Brt.FmlaNum => (null, Markup.Number(data.F64())),
            Brt.FmlaBool => ("b", data.U8() != 0 ? "1" : "0"),
            _ => ("e", FormulaReader.Error(data.U8())),
        };
        cell.AlwaysCalc = (data.U16() & 2) != 0;
        var always = cell.AlwaysCalc ? " ca=\"1\"" : "";
        var tokens = data.Bytes(data.Count());
        var extra = data.Left >= 4 ? data.Bytes(data.Count()) : [];
        if (tokens.Length != 5 || tokens[0] != 0x01 || extra.Length < 4)
        {
            Cell(xml, cell, "<f" + always + WorkbookPart.FormulaContent(Text(tokens, extra, FormulaPlace.Cell, cell, context)) + "</f>");
            return false;
        }
        // PtgExp: the cell belongs to a group whose first cell it names.
        var begins = (Row: BinaryPrimitives.ReadInt32LittleEndian(tokens[1..]), Column: BinaryPrimitives.ReadInt32LittleEndian(extra));
        if (begins == (cell.Row, cell.Column))
            return true;
        if (!groups.TryGetValue(begins, out var number))
            context.Diagnostics.Note(context.Part, "a formula refers to a group that is not there");
        else if (number >= 0)
        {
            Cell(xml, cell, "<f t=\"shared\"" + always + " si=\"" + number.ToString(CultureInfo.InvariantCulture) + "\"/>");
            return false;
        }
        Cell(xml, cell, cell.AlwaysCalc ? "<f ca=\"1\"/>" : null);
        return false;
    }

    static string Text(ReadOnlySpan<byte> tokens, ReadOnlySpan<byte> extra, FormulaPlace place, in CellMarkup cell, ExchangeContext context)
    {
        try
        {
            return FormulaReader.Read(tokens, extra, context.Book!, cell.Row, cell.Column, place);
        }
        catch (InvalidDataException e)
        {
            context.Diagnostics.Note(context.Part, e.Message);
            return "#REF!";
        }
    }

    /// <summary>The formula element of a group's first cell: a shared formula or an array formula.</summary>
    static string Group(ref Fields data, int type, in CellMarkup cell, ExchangeContext context, Groups groups)
    {
        var area = Rfx(ref data);
        var always = cell.AlwaysCalc ? " ca=\"1\"" : "";
        var array = type == Brt.ArrFmla;
        var kept = array && (data.U8() & 1) != 0;
        var text = WorkbookPart.FormulaContent(Text(data.Bytes(data.Count()), data.Left >= 4 ? data.Bytes(data.Count()) : [], array ? FormulaPlace.Cell : FormulaPlace.Shared, cell, context));
        if (array)
        {
            groups[(cell.Row, cell.Column)] = -1;
            return "<f t=\"array\"" + (kept ? " aca=\"1\"" : "") + " ref=\"" + area + "\"" + always + text + "</f>";
        }
        var number = groups.Shared++;
        groups[(cell.Row, cell.Column)] = number;
        return "<f t=\"shared\" ref=\"" + area + "\"" + always + " si=\"" + number.ToString(CultureInfo.InvariantCulture) + "\"" + text + "</f>";
    }

    /// <summary>The formula element of a table of values: what is put into which cells.</summary>
    static string Table(ref Fields data, Groups groups)
    {
        var area = Rfx(ref data);
        if (RangeRef.TryParse(area, out var range))
            groups.Tables.Add(range);
        var (one, two) = (Exchange.Place(data.I32(), data.I32()), Exchange.Place(data.I32(), data.I32()));
        var flags = data.U8();
        var both = (flags & 2) != 0;
        return "<f t=\"dataTable\" ref=\"" + area + "\"" + (both ? " dt2D=\"1\"" : "") + ((flags & 1) != 0 ? " dtr=\"1\"" : "") + ((flags & 4) != 0 ? " del1=\"1\"" : "") + ((flags & 8) != 0 ? " del2=\"1\"" : "")
            + " r1=\"" + one + "\"" + (both ? " r2=\"" + two + "\"" : "") + ((flags & 16) != 0 ? " ca=\"1\"" : "") + "/>";
    }

    static Markup Start(Markup xml, in CellMarkup cell) =>
        xml.Start("c").Attr("r", new CellRef(cell.Row, cell.Column).ToString()).Attr("s", cell.Style, 0).Attr("t", cell.Type).Attr("cm", cell.CellMeta, 0).Attr("vm", cell.ValueMeta, 0).Flag("ph", cell.Phonetic);

    static void Cell(Markup xml, in CellMarkup cell, string? formula)
    {
        Start(xml, cell);
        if (formula != null)
            xml.Raw(formula);
        if (cell.Value is { Length: > 0 } text && cell.Type == "str")
            xml.TextElement("v", text);
        else if (cell.Value is { } value)
            xml.Start("v").Raw(value).End();
        xml.End();
    }

    /// <summary>An UncheckedRfX as a reference.</summary>
    internal static string Rfx(ref Fields data)
    {
        var (r1, r2, c1, c2) = (data.I32(), data.I32(), data.I32(), data.I32());
        return WorkbookPart.Range(r1, c1, r2, c2);
    }

    /// <summary>An RkNumber: thirty bits of an integer or of a double's high bits, divided by 100 where it says so.</summary>
    internal static double Rk(uint rk)
    {
        double value = (rk & 2) != 0 ? (int)rk >> 2 : BitConverter.Int64BitsToDouble((long)(rk & 0xFFFFFFFC) << 32);
        return (rk & 1) != 0 ? value / 100 : value;
    }
}
