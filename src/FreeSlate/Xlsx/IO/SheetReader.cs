using System.Globalization;
using System.Text;
using System.Xml;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// Reads a sheet's part in one pass: the cells of sheetData into the sheet's rows, every other child of the root kept as
/// the markup it is (a section), in its order, to be written as it was unless the sheet changes what it says.
/// </summary>
static class SheetReader
{
    const string Ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac", Macros = "http://schemas.microsoft.com/office/excel/2006/main";

    public static void Read(Worksheet sheet, byte[] bytes, SharedStrings strings, bool date1904)
    {
        using var reader = XmlReader.Create(new MemoryStream(bytes, false), XmlOut.Document);
        reader.MoveToContent();
        // A macro sheet has a root of its own (xm:macrosheet), and in it what other sheets have.
        var main = reader.NamespaceURI != Macros ? reader.NamespaceURI : reader.LookupNamespace("") is { Length: > 0 } within ? within : sheet.MainNamespace;
        sheet.MainNamespace = main;
        sheet.RootName = reader.Name;
        var start = new StringBuilder("<").Append(reader.Name);
        while (reader.MoveToNextAttribute())
        {
            if (reader.Prefix == "xmlns" && reader.Value == Ac)
                sheet.DescentPrefix = reader.LocalName;
            start.Append(' ').Append(reader.Name).Append("=\"");
            XmlOut.Escape(start, reader.Value, attribute: true);
            start.Append('"');
        }
        reader.MoveToElement();
        sheet.RootStart = start.Append('>').ToString();
        if (reader.IsEmptyElement)
            return;
        reader.Read();
        while (!reader.EOF && reader.Depth > 0)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            var own = reader.NamespaceURI == main;
            var name = own ? reader.LocalName : "";
            if (name == "sheetData" && !sheet.Sections.Exists(s => s.Name == "sheetData"))
            {
                ReadData(reader, sheet, strings, date1904);
                sheet.Sections.Add(new SheetSection("sheetData", null));
            }
            else
                sheet.Sections.Add(new SheetSection(name, reader.ReadOuterXml()));
        }
        sheet.Cells.Trim();
        sheet.MarkFilled();
    }

    static void ReadData(XmlReader reader, Worksheet sheet, SharedStrings strings, bool date1904)
    {
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return;
        }
        var cells = sheet.Cells;
        var depth = reader.Depth;
        var rowIndex = -1;
        Dictionary<int, Formula>? shared = null;
        List<RangeRef>? filled = null;
        reader.Read();
        while (reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            if (reader.LocalName != "row")
            {
                reader.Skip();
                continue;
            }
            var r = rowIndex + 1;
            var (height, descent, style, flags, level) = (double.NaN, double.NaN, 0, RowFlags.None, 0);
            while (reader.MoveToNextAttribute())
            {
                switch (reader.LocalName)
                {
                    case "r": r = Integer(reader.Value) - 1; break;
                    case "ht": height = Number(reader.Value); break;
                    case "s": style = Integer(reader.Value); break;
                    case "customFormat": if (Flag(reader.Value)) flags |= RowFlags.CustomFormat; break;
                    case "hidden": if (Flag(reader.Value)) flags |= RowFlags.Hidden; break;
                    case "customHeight": if (Flag(reader.Value)) flags |= RowFlags.CustomHeight; break;
                    case "collapsed": if (Flag(reader.Value)) flags |= RowFlags.Collapsed; break;
                    case "thickTop": if (Flag(reader.Value)) flags |= RowFlags.ThickTop; break;
                    case "thickBot": if (Flag(reader.Value)) flags |= RowFlags.ThickBottom; break;
                    case "ph": if (Flag(reader.Value)) flags |= RowFlags.Phonetic; break;
                    case "outlineLevel": level = Integer(reader.Value); break;
                    case "dyDescent": descent = Number(reader.Value); break;
                }
            }
            reader.MoveToElement();
            if ((uint)r >= Grid.Rows)
            {
                reader.Skip();
                continue;
            }
            rowIndex = r;
            // A row the file lists is a row of the sheet, also where it says nothing: Excel counts it among the used ones.
            var row = cells.EnsureRow(r);
            row.Height = height;
            row.Descent = descent;
            row.Style = Math.Max(0, style);
            row.Flags = flags;
            row.OutlineLevel = (byte)Math.Clamp(level, 0, 7);
            if (reader.IsEmptyElement)
            {
                reader.Read();
                continue;
            }
            var rowDepth = reader.Depth;
            var column = -1;
            reader.Read();
            while (reader.Depth > rowDepth)
            {
                if (reader.NodeType != XmlNodeType.Element)
                    reader.Read();
                else if (reader.LocalName != "c")
                    reader.Skip();
                else
                    ReadCell(reader, sheet, strings, date1904, r, row, ref column, ref shared, ref filled);
            }
            reader.Read();
        }
        reader.Read();
    }

    static void ReadCell(XmlReader reader, Worksheet sheet, SharedStrings strings, bool date1904, int r, OwnRow row, ref int column,
        ref Dictionary<int, Formula>? shared, ref List<RangeRef>? filled)
    {
        var c = column + 1;
        var style = 0;
        string? type = null;
        CellExtra? extra = null;
        while (reader.MoveToNextAttribute())
        {
            switch (reader.LocalName)
            {
                case "r":
                    if (CellRef.TryParse(reader.Value, out var place))
                        c = place.Column;
                    break;
                case "s": style = Integer(reader.Value); break;
                case "t": type = reader.Value; break;
                case "cm": extra = (extra ?? new()) with { CellMetadata = (uint)Math.Max(0, Integer(reader.Value)) }; break;
                case "vm": extra = (extra ?? new()) with { ValueMetadata = (uint)Math.Max(0, Integer(reader.Value)) }; break;
                case "ph": if (Flag(reader.Value)) extra = (extra ?? new()) with { Phonetic = true }; break;
            }
        }
        reader.MoveToElement();
        if ((uint)c >= Grid.Columns)
        {
            reader.Skip();
            return;
        }
        column = c;

        string? value = null;
        object? inline = null;
        Formula? formula = null;
        var flags = CellFlags.None;
        if (!reader.IsEmptyElement)
        {
            var depth = reader.Depth;
            reader.Read();
            while (reader.Depth > depth)
            {
                if (reader.NodeType != XmlNodeType.Element)
                {
                    reader.Read();
                    continue;
                }
                switch (reader.LocalName)
                {
                    case "v": value = XmlOut.ReadText(reader); break;
                    case "f": formula = ReadFormula(reader, sheet, r, c, ref shared, ref filled, ref flags, ref extra); break;
                    case "is": inline = RichText.Read(reader); break;
                    case "extLst": extra = (extra ?? new()) with { Extensions = reader.ReadOuterXml() }; break;
                    default: reader.Skip(); break;
                }
            }
        }
        reader.Read();

        ref var cell = ref row.Ensure(c);
        cell.Style = Math.Max(0, style);
        cell.Flags = flags;
        cell.Item = null;
        cell.Number = 0;
        cell.Kind = ValueKind.Empty;
        switch (type)
        {
            case "s":
                if (value != null && int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index) && (uint)index < (uint)strings.Count)
                    (cell.Kind, cell.Item) = (ValueKind.Text, strings[index]);
                break;
            case "str":
                if (value != null)
                    (cell.Kind, cell.Item) = (ValueKind.Text, XString.Decode(value));
                break;
            case "inlineStr":
                if (inline != null)
                    (cell.Kind, cell.Item) = (ValueKind.Text, inline);
                else if (value != null)
                    (cell.Kind, cell.Item) = (ValueKind.Text, XString.Decode(value));
                break;
            case "b":
                if (value is { Length: > 0 })
                    (cell.Kind, cell.Number) = (ValueKind.Logical, value is "1" or "true" or "TRUE" ? 1 : 0);
                break;
            case "e":
                if (value is { Length: > 0 })
                {
                    var error = CellErrors.TryParse(value, out var named) ? named : CellError.Value;
                    (cell.Kind, cell.Number) = (ValueKind.Error, (double)error);
                }
                break;
            case "d":
                if (value is { Length: > 0 })
                {
                    if (!DateSerial.TryParse(value, date1904, out var serial))
                        (cell.Kind, cell.Item) = (ValueKind.Text, value);
                    else if (serial < 0)
                        (cell.Kind, cell.Number) = (ValueKind.Error, (double)CellError.Value);
                    else
                        (cell.Kind, cell.Number) = (ValueKind.Number, serial);
                }
                break;
            default:
                if (value is not { Length: > 0 })
                {
                    if (inline != null)
                        (cell.Kind, cell.Item) = (ValueKind.Text, inline);
                }
                else if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
                {
                    // As Excel reads numbers: what is too large for a number is the error #NULL!, what is too small to keep its digits is zero.
                    if (!double.IsFinite(number))
                        (cell.Kind, cell.Number) = (ValueKind.Error, (double)CellError.Null);
                    else
                        (cell.Kind, cell.Number) = (ValueKind.Number, Math.Abs(number) < SmallestNumber ? 0 : number);
                }
                else
                    (cell.Kind, cell.Item) = (ValueKind.Text, value);
                break;
        }
        // A formula's text result is written with the cell (type str); one that points into the shared texts Excel reads as
        // #VALUE!, in the cell of the formula and in every cell an array formula or a data table fills.
        if (type is "s" or "inlineStr" && (formula != null || filled != null && Filled(filled, r, c)))
            (cell.Kind, cell.Item, cell.Number) = (ValueKind.Error, null, (double)CellError.Value);
        // The value's metadata leads to what the cell's own text only stands for: one of the errors older versions do not know, or a rich value.
        if (extra is { ValueMetadata: > 0 } && sheet.Workbook.Metadata.Value(extra.ValueMetadata) is { } rich && cell.Hold(rich))
            extra = extra with { ValueMetadata = 0 };
        // What stands behind a text or a number a cube function gave belongs to the value and goes with it.
        else if (extra is { ValueMetadata: > 0 } && sheet.Workbook.Metadata.Cube(extra.ValueMetadata) is { } cube && (cell.Kind == ValueKind.Number || cell.Item is string))
        {
            cell.Item = cell.Kind == ValueKind.Number ? cube : cube.Showing((string)cell.Item!);
            extra = extra with { ValueMetadata = 0 };
        }
        if (formula != null)
            cell.SetFormula(formula);
        if (extra is { IsEmpty: false })
        {
            cell.Flags |= CellFlags.Extra;
            sheet.Extras[Grid.Key(r, c)] = extra;
        }
    }

    /// <summary>Whether a cell lies in one of the ranges array formulas and data tables read so far fill; ranges the rows have passed are dropped.</summary>
    static bool Filled(List<RangeRef> filled, int r, int c)
    {
        for (var i = filled.Count - 1; i >= 0; i--)
        {
            if (filled[i].LastRow < r)
                filled.RemoveAt(i);
            else if (filled[i].Contains(r, c))
                return true;
        }
        return false;
    }

    static Formula? ReadFormula(XmlReader reader, Worksheet sheet, int r, int c, ref Dictionary<int, Formula>? shared, ref List<RangeRef>? filled,
        ref CellFlags flags, ref CellExtra? extra)
    {
        string? type = null, range = null, input1 = null, input2 = null;
        var si = -1;
        bool always = false, alwaysArray = false, twoDimensional = false, rowInput = false, deleted1 = false, deleted2 = false;
        while (reader.MoveToNextAttribute())
        {
            switch (reader.LocalName)
            {
                case "t": type = reader.Value; break;
                case "ref": range = reader.Value; break;
                case "si": si = Integer(reader.Value); break;
                case "ca": always = Flag(reader.Value); break;
                case "aca": alwaysArray = Flag(reader.Value); break;
                case "dt2D": twoDimensional = Flag(reader.Value); break;
                case "dtr": rowInput = Flag(reader.Value); break;
                case "del1": deleted1 = Flag(reader.Value); break;
                case "del2": deleted2 = Flag(reader.Value); break;
                case "r1": input1 = reader.Value; break;
                case "r2": input2 = reader.Value; break;
                case "bx": if (Flag(reader.Value)) extra = (extra ?? new()) with { AssignsName = true }; break;
            }
        }
        reader.MoveToElement();
        var text = XmlOut.ReadText(reader);
        if (text.StartsWith('='))
            text = text[1..];
        if (extra is { AssignsName: true })
            text = MacroSheetText.Assigning(text);
        if (always)
            flags |= CellFlags.Always;
        var here = new RangeRef(r, c, r, c);
        switch (type)
        {
            case "shared":
                if (text.Length > 0)
                {
                    var master = new Formula(text, r, c);
                    if (si >= 0 && range != null)
                        (shared ??= [])[si] = master;
                    return master;
                }
                return si >= 0 && shared != null && shared.TryGetValue(si, out var of) ? of : null;
            case "array":
                if (text.Length == 0)
                    return null;
                flags |= CellFlags.ArrayAnchor;
                var array = new ArrayFormula
                {
                    Range = range != null && RangeRef.TryParse(range, out var whole) ? whole : here, Always = alwaysArray,
                    Dynamic = extra is { CellMetadata: > 0 } && sheet.Workbook.Metadata.IsDynamicArray(extra.CellMetadata),
                };
                sheet.Arrays[Grid.Key(r, c)] = array;
                if (array.Range != here)
                    (filled ??= []).Add(array.Range);
                return new Formula(text, r, c);
            case "dataTable":
                flags |= CellFlags.TableAnchor;
                var table = new DataTable
                {
                    Range = range != null && RangeRef.TryParse(range, out var inner) ? inner : here,
                    TwoDimensional = twoDimensional, RowInput = rowInput, Deleted1 = deleted1, Deleted2 = deleted2, Input1 = input1, Input2 = input2,
                    Always = always,
                };
                sheet.DataTables[Grid.Key(r, c)] = table;
                (filled ??= []).Add(table.Range);
                return null;
            default:
                return text.Length > 0 ? new Formula(text, r, c) : null;
        }
    }

    /// <summary>The smallest number Excel keeps (the smallest with all its digits); anything nearer to zero is zero.</summary>
    const double SmallestNumber = 2.2250738585072014E-308;

    internal static int Integer(string text) =>
        int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;

    internal static double Number(string text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value : double.NaN;

    internal static bool Flag(string text) => text is "1" or "true" or "on";
}
