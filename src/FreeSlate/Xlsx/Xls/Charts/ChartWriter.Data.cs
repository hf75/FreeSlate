using System.Buffers.Binary;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    /// <summary>The cells of the sheets charts refer to, by row and column, made when the first one asks for them.</summary>
    readonly Dictionary<int, Dictionary<(int Row, int Column), int>> chartCells = [];

    /// <summary>How many cells may still be looked at for the values charts keep: a damaged file can name the whole sheet in every series.</summary>
    int chartValuesLeft = 4_000_000;

    sealed partial class ChartWriter
    {
        /// <summary>The cells a series, a name or a title takes its values from.</summary>
        sealed class Source
        {
            public string Formula = "";
            public readonly List<(int Sheet, RangeRef Area)> Areas = [];

            /// <summary>Whether all of it are cells of this workbook.</summary>
            public bool Known = true;
        }

        enum ValueKind : byte { Empty, Number, Text, Error }

        readonly record struct Point(ValueKind Kind, double Number, string? Text, int Format);

        // ------------------------------------------------------------------------------------------------------------
        // References

        /// <summary>The cells a BRAI record names ([MS-XLS] 2.4.29); null where it names none.</summary>
        Source? Reference(ChartNode brai)
        {
            var length = brai.U16(6);
            if (brai.U8(1) != 2 || length == 0 || 8 + length > brai.Data.Length)
                return null;
            var formula = new XlsFormula(brai.Data[8..(8 + length)], []) { Sheets = source.Sheets, FirstName = source.FirstName };
            var result = new Source();
            try
            {
                if (owner.decoder.Text(formula, FormulaPlace.Cell, sheet, 0, 0) is not { } text)
                    return null;
                var parts = owner.decoder.Parse(formula, FormulaPlace.Cell, sheet, 0, 0);
                // A name is called through the workbook itself, which files before Excel 97 leave to be known (measured).
                result.Formula = Older && parts is NameNode { Sheet: null } ? "[0]!" + text : text;
                if (parts != null)
                    Gather(parts, result, 0);
            }
            catch (FormatException)
            {
                return null;
            }
            return result;
        }

        void Gather(Node node, Source result, int depth)
        {
            switch (node)
            {
                case RefNode { Sheet: { Book: null, First: { } name } sheets } reference when (sheets.Last ?? name) == name && SheetOf(name) is >= 0 and var at:
                    result.Areas.Add((at, reference.Resolve(0, 0)));
                    break;
                case BinaryNode { Op: BinaryOp.Union } both when depth < 256:
                    Gather(both.Left, result, depth + 1);
                    Gather(both.Right, result, depth + 1);
                    break;
                case ParenNode inner when depth < 256:
                    Gather(inner.Inner, result, depth + 1);
                    break;
                case NameNode name when depth < 256 && NamedCells(name) is { } named:
                    Gather(named, result, 128 + depth);
                    break;
                default:
                    result.Known = false;
                    break;
            }
        }

        int SheetOf(string name) => owner.book.Sheets.FindIndex(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

        /// <summary>What a name of this workbook stands for.</summary>
        Node? NamedCells(NameNode name)
        {
            var book = owner.book;
            var of = name.Sheet?.First is { } first ? SheetOf(first) + 1 : 0;
            var called = Xlsx.DefinedNames.Plain(name.Name);
            var found = book.Names.Find(n => n.Sheet == of && of > 0 && string.Equals(n.Name, called, StringComparison.OrdinalIgnoreCase))
                        ?? book.Names.Find(n => n.Sheet == 0 && string.Equals(n.Name, called, StringComparison.OrdinalIgnoreCase));
            return found == null || name.Sheet?.Book is not (null or "0") ? null : owner.decoder.Parse(found.Formula, FormulaPlace.Name, Math.Max(found.Sheet - 1, 0), 0, 0);
        }

        // ------------------------------------------------------------------------------------------------------------
        // Values

        /// <summary>The cells of a reference in their order, those out of sight left out where the chart shows only what is seen.</summary>
        /// <param name="words">Whether they are the text of a name or a title, which is shown from cells out of sight too.</param>
        List<Point>? Points(Source from, bool words = false)
        {
            if (!from.Known)
                return null;
            var seen = Settings.Bit(0, 1) && !words;
            var result = new List<Point>();
            foreach (var (of, area) in from.Areas)
            {
                var here = owner.book.Sheets[of];
                var cells = owner.ChartCells(of);
                // A reference to whole columns ends where the sheet's cells end.
                var lastRow = area.LastRow >= 65535 ? Math.Max(cells.Count == 0 ? area.Row : cells.Keys.Max(k => k.Row), area.Row) : area.LastRow;
                for (var row = area.Row; row <= lastRow; row++)
                {
                    if (seen && here.Rows.TryGetValue(row, out var line) && line.Hidden)
                        continue;
                    for (var column = area.Column; column <= area.LastColumn; column++)
                    {
                        if (seen && Hidden(here, column))
                            continue;
                        if (--owner.chartValuesLeft < 0)
                            return null;
                        result.Add(cells.TryGetValue((row, column), out var at) ? Value(here.Cells[at]) : default);
                    }
                }
            }
            return result;
        }

        static bool Hidden(XlsSheet sheet, int column)
        {
            foreach (var c in sheet.Columns)
            {
                if (column >= c.First && column <= c.Last)
                    return c.Hidden;
            }
            return false;
        }

        Point Value(XlsCell cell)
        {
            var format = (uint)cell.Xf < (uint)owner.book.Xfs.Count ? owner.book.Xfs[cell.Xf].Format : 0;
            Point Error(int code) => new(ValueKind.Error, 0, ErrorText(code), format);
            if (cell.Formula is { } formula)
            {
                return formula.ValueKind switch
                {
                    0 => new(ValueKind.Number, formula.Number, null, format),
                    2 => new(ValueKind.Number, formula.Code, null, format),
                    3 => Error(formula.Code),
                    1 => new(ValueKind.Text, 0, formula.Text ?? "", format),
                    _ => new(ValueKind.Text, 0, "", format),
                };
            }
            return cell.Kind switch
            {
                XlsValue.Number => new(ValueKind.Number, cell.Number, null, format),
                XlsValue.Text => new(ValueKind.Text, 0, cell.Index < 0 ? cell.Text ?? "" : cell.Index < owner.book.Strings.Count ? owner.book.Strings[cell.Index].Text : "", format),
                XlsValue.Logical => new(ValueKind.Number, cell.Index != 0 ? 1 : 0, null, format),
                XlsValue.Error => Error(cell.Index),
                _ => new(ValueKind.Empty, 0, null, format),
            };
        }

        static string ErrorText(int code) => code switch { 0x00 => "#NULL!", 0x07 => "#DIV/0!", 0x0F => "#VALUE!", 0x17 => "#REF!", 0x1D => "#NAME?", 0x24 => "#NUM!", _ => "#N/A" };

        /// <summary>The code of a number format as a package has it.</summary>
        string FormatCode(int id)
        {
            if (owner.book.Formats.TryGetValue(id, out var code))
                return NumberFormat.Filed(code);
            return id != 0 && Culture.EnUS.Words.BuiltIn.TryGetValue(id, out var usual) ? NumberFormat.Filed(usual) : "General";
        }

        // ------------------------------------------------------------------------------------------------------------
        // Their markup

        static XElement PointMarkup(int index, string value) => new(C + "pt", new XAttribute("idx", Text(index)), new XElement(C + "v", value));

        /// <summary>Numbers of cells: the reference, and what the cells hold as far as it is known.</summary>
        XElement NumberReference(Source from, ChartNode brai, int kind, int series)
        {
            var result = new XElement(C + "numRef", new XElement(C + "f", from.Formula));
            // Of cells that are all out of sight nothing is kept (measured).
            if ((Points(from) ?? Kept(kind, series)) is { Count: > 0 } points)
                result.Add(Numbers("numCache", points, brai));
            return result;
        }

        /// <summary>The format that stands for all values: that of the second one (measured; the others say theirs themselves).</summary>
        static int? Common(List<Point> points) => points.Count == 0 ? null : points[Math.Min(points.Count - 1, 1)].Format;

        XElement Numbers(string name, List<Point> points, ChartNode brai)
        {
            var first = brai.Bit(2, 0) ? brai.U16(4) : Common(points) ?? brai.U16(4);
            var result = new XElement(C + name, new XElement(C + "formatCode", FormatCode(first)), Value("ptCount", points.Count));
            for (var i = 0; i < points.Count; i++)
            {
                if (points[i].Kind == ValueKind.Empty)
                    continue;
                var point = PointMarkup(i, points[i].Kind switch { ValueKind.Number => Text(points[i].Number), ValueKind.Error => points[i].Text!, _ => "0" });
                if (points[i].Format != first && !brai.Bit(2, 0) && FormatCode(points[i].Format) is var code && code != FormatCode(first))
                    point.Add(new XAttribute("formatCode", code));
                result.Add(point);
            }
            return result;
        }

        XElement StringReference(Source from)
        {
            var result = new XElement(C + "strRef", new XElement(C + "f", from.Formula));
            if (Points(from, true) is { } points)
                result.Add(Strings("strCache", points));
            else if (from.Formula.Contains("#REF!", StringComparison.Ordinal))
                result.Add(Strings("strCache", [new(ValueKind.Error, 0, "#REF!", 0)]));
            return result;
        }

        XElement Strings(string name, List<Point> points)
        {
            var result = new XElement(C + name, Value("ptCount", points.Count));
            for (var i = 0; i < points.Count; i++)
            {
                if (points[i].Kind != ValueKind.Empty)
                    result.Add(PointMarkup(i, Shown(points[i])));
            }
            return result;
        }

        /// <summary>A value as its cell shows it.</summary>
        string Shown(Point point) => point.Kind switch
        {
            ValueKind.Number => NumberFormat.Parse(FormatCode(point.Format)).Format(point.Number, Culture.EnUS, owner.book.Date1904).Text,
            ValueKind.Empty => "",
            _ => FreeSlate.Xlsx.Strings.XString.Encode(ShapeMarkup.Clean(point.Text!)),
        };

        /// <summary>The categories of a series: numbers, texts, or texts of several levels; and the values of a chart's horizontal direction.</summary>
        XElement? Categories(ChartNode node, int index, string name, bool across)
        {
            var brai = node.All(ChartNode.Brai).FirstOrDefault(b => b.U8(0) == 2);
            if (brai == null)
                return null;
            if (Reference(brai) is { } from)
            {
                if (from.Known && from.Areas is [var (_, area)] && Levels(area, across) is > 1 and < 20 and var levels)
                    return new XElement(C + name, new XElement(C + "multiLvlStrRef", new XElement(C + "f", from.Formula), LevelCache(from, levels, across)));
                var points = Points(from) ?? Kept(2, index);
                if (points is { Count: 0 })
                    return null;
                if (points != null && points.Exists(p => p.Kind == ValueKind.Text))
                    return new XElement(C + name, new XElement(C + "strRef", new XElement(C + "f", from.Formula), Strings("strCache", points)));
                return new XElement(C + name, new XElement(C + "numRef", new XElement(C + "f", from.Formula), points != null ? Numbers("numCache", points, brai) : null));
            }
            if (brai.U8(1) != 1 || Kept(2, index) is not { Count: > 0 } kept)
                return null;
            // Numbers of the chart itself are as many as the series says; those it does not keep are zero (measured).
            if (!kept.Exists(p => p.Kind == ValueKind.Text) && node.U16(4) is > 0 and <= 32000 and var count)
                kept = [.. Enumerable.Range(0, count).Select(i => i < kept.Count && kept[i].Kind != ValueKind.Empty ? kept[i] : new(ValueKind.Number, 0, null, 0))];
            return new XElement(C + name, kept.Exists(p => p.Kind == ValueKind.Text) ? Strings("strLit", kept) : Numbers("numLit", kept, brai));
        }

        /// <summary>How many levels an area of categories has: its columns for values that stand in a column, its rows for those in a row.</summary>
        static int Levels(RangeRef area, bool across) => across ? area.LastRow - area.Row + 1 : area.LastColumn - area.Column + 1;

        XElement? LevelCache(Source from, int levels, bool across)
        {
            var (of, area) = from.Areas[0];
            var result = new XElement(C + "multiLvlStrCache");
            for (var level = levels - 1; level >= 0; level--)
            {
                var part = new Source();
                part.Areas.Add((of, across ? new RangeRef(area.Row + level, area.Column, area.Row + level, area.LastColumn)
                    : new RangeRef(area.Row, area.Column + level, area.LastRow, area.Column + level)));
                if (Points(part) is not { } points)
                    return null;
                if (level == levels - 1)
                    result.Add(Value("ptCount", points.Count));
                var line = new XElement(C + "lvl");
                for (var i = 0; i < points.Count; i++)
                {
                    if (points[i].Kind != ValueKind.Empty)
                        line.Add(PointMarkup(i, Shown(points[i])));
                }
                result.Add(line);
            }
            return result;
        }

        /// <summary>The values of a series (1) or the sizes of its bubbles (3).</summary>
        XElement? Values(ChartNode node, int index, int kind, string name)
        {
            var brai = node.All(ChartNode.Brai).FirstOrDefault(b => b.U8(0) == kind);
            if (brai == null)
                return null;
            if (Reference(brai) is { } from)
                return new XElement(C + name, NumberReference(from, brai, kind, index));
            return brai.U8(1) == 1 && Kept(kind, index) is { Count: > 0 } kept ? new XElement(C + name, Numbers("numLit", kept, brai)) : null;
        }

        // ------------------------------------------------------------------------------------------------------------
        // The values the chart itself keeps

        Dictionary<(int Kind, int Series), List<Point>>? kept;

        /// <summary>The values the chart keeps of a series ([MS-XLS] 2.2.3.2): of its values (1), its categories (2), its bubbles (3).</summary>
        List<Point>? Kept(int kind, int series)
        {
            if (kept == null)
            {
                kept = [];
                var of = 0;
                foreach (var node in root.Nodes)
                {
                    if (node.Type == ChartNode.SiIndex)
                    {
                        of = node.U16(0);
                        continue;
                    }
                    if (of == 0 || node.Type is not (Rt.Number or Rt.Label or Rt.BoolErr or Rt.Blank))
                        continue;
                    var (row, column) = (node.U16(0), node.U16(2));
                    if (row >= 32000)
                        continue;
                    if (!kept.TryGetValue((of, column), out var list))
                        kept[(of, column)] = list = [];
                    while (list.Count < row)
                        list.Add(default);
                    var point = node.Type switch
                    {
                        Rt.Number => new Point(ValueKind.Number, node.Real(6), null, 0),
                        Rt.BoolErr => node.U8(7) != 0 ? new Point(ValueKind.Error, 0, ErrorText(node.U8(6)), 0) : new Point(ValueKind.Number, node.U8(6), null, 0),
                        Rt.Label => new Point(ValueKind.Text, 0, KeptText(node), 0),
                        _ => default,
                    };
                    if (row < list.Count)
                        list[row] = point;
                    else
                        list.Add(point);
                }
            }
            return kept.GetValueOrDefault((kind, series));
        }

        string KeptText(ChartNode label)
        {
            try
            {
                return owner.book.Version < 0x0600
                    ? (owner.book.Characters ?? System.Text.Encoding.Latin1).GetString(label.Data.AsSpan(Math.Min(8, label.Data.Length), Math.Min(label.U16(6), Math.Max(label.Data.Length - 8, 0))))
                    : BiffRecord.Over(label.Data, 6, label.Data.Length - 6).XLUnicodeString();
            }
            catch (InvalidDataException)
            {
                return "";
            }
        }
    }

    /// <summary>Where each cell of a sheet stands among its cells.</summary>
    Dictionary<(int Row, int Column), int> ChartCells(int sheet)
    {
        if (chartCells.TryGetValue(sheet, out var known))
            return known;
        var cells = new Dictionary<(int, int), int>();
        var list = book.Sheets[sheet].Cells;
        for (var i = 0; i < list.Count; i++)
            cells[(list[i].Row, list[i].Column)] = i;
        return chartCells[sheet] = cells;
    }
}
