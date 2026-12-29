using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

/// <summary>
/// The formulas in the cells of a text's tables. Word has them as fields whose results stand in the text until somebody updates them;
/// here a cell is calculated itself, and anew whenever the file is opened. So only a formula that comes to what the document shows is
/// written as one, and the cells it reads say the number Word counts them with, whatever stands round it.
/// </summary>
sealed partial class OdtWriter
{
    /// <summary>The formula a field was read from, as long as nobody has changed its code.</summary>
    static string? Original(XElement? begin, string code) =>
        (string?)begin?.Attribute(Wml.Own + "formula") is { } formula && (string?)begin.Attribute(Wml.Own + "code") == code.Trim() ? formula : null;

    /// <summary>What a cell says beside its text.</summary>
    /// <param name="Attributes">Its formula and its number.</param>
    /// <param name="Style">The look of its number, as a data style without a name.</param>
    /// <param name="Live">Whether it is calculated: its field is not written then.</param>
    sealed record Worth(XAttribute[] Attributes, XElement? Style, bool Live);

    /// <summary>The cells of a table as formulas see them.</summary>
    sealed class Calculation : FieldFormula.ICells
    {
        /// <summary>A cell that shows nothing but what a formula comes to.</summary>
        sealed record Formula(string Code, string Shown, string? Language, string? Original);

        readonly CultureInfo culture;
        readonly List<List<(CellModel Model, string Text, bool Plain, Formula? Formula)>> rows;
        readonly Dictionary<CellModel, Worth> worth = new(ReferenceEqualityComparer.Instance);

        /// <summary>What a cell says beside its text; null for one no formula concerns.</summary>
        public Worth? Of(CellModel cell) => worth.GetValueOrDefault(cell);

        /// <summary>The calculation of a table; null where nothing in it is calculated.</summary>
        /// <param name="told">Whether what is written is to be compared with a file, which has its own looks.</param>
        public static Calculation? Read(TableModel table, Func<CellModel, XElement?> element, CultureInfo culture, bool told)
        {
            // Cells are named by their places: where one is left out or put in, the names mean others.
            if (table.Rows.Any(r => r.Format.Hidden || r.Cells.Count == 0 || r.Format.GridBefore > 0 || r.Cells[0].Column > 0))
                return null;
            var result = new Calculation(table, element, culture);
            if (!result.rows.Any(r => r.Any(c => c.Formula != null)))
                return null;
            result.Calculate(told);
            return result;
        }

        Calculation(TableModel table, Func<CellModel, XElement?> element, CultureInfo culture)
        {
            this.culture = culture;
            rows = [.. table.Rows.Select(r => r.Cells.Select(c =>
            {
                var (text, plain, formula) = Said(element(c));
                return (c, text, plain, formula);
            }).ToList())];
        }

        public int Rows => rows.Count;

        public int Count(int row) => rows[row].Count;

        public string Text(int row, int cell) => rows[row][cell].Text;

        public int Across(int row, (int Row, int Cell) other)
        {
            var column = rows[other.Row][other.Cell].Model.Column;
            return rows[row].FindIndex(c => c.Model.Column <= column && column < c.Model.Column + Math.Max(1, c.Model.Format.GridSpan));
        }

        sealed record Place(Calculation Table, int Row, int Cell) : FieldFormula.IPlace
        {
            (int Row, int Cell) FieldFormula.IPlace.At => (Row, Cell);

            public string? Bookmark(string name) => null;

            FieldFormula.ICells? FieldFormula.IPlace.Table(string? bookmark) => bookmark == null ? Table : null;
        }

        /// <summary>What a cell says, whether that is one stretch of letters alone, and the formula it is the result of.</summary>
        static (string Text, bool Plain, Formula? Formula) Said(XElement? tc)
        {
            if (tc == null)
                return ("", false, null);
            var paragraphs = tc.Descendants(W + "p").Where(p => p.Ancestors().First(a => a.Name == W + "tc" || a.Name.LocalName == "txbxContent") == tc).ToList();
            var text = new StringBuilder();
            var (plain, whole, begin, code, fields, looks) = (paragraphs.Count == 1, paragraphs.Count == 1, (XElement?)null, new StringBuilder(), 0, new HashSet<string>(StringComparer.Ordinal));
            string? language = null;
            foreach (var paragraph in paragraphs)
            {
                if (text.Length > 0)
                    text.Append('\n');
                // Of each field open the innermost last, whether its result has begun.
                var open = new List<bool>();
                foreach (var e in paragraph.Descendants().Where(e => e.Ancestors().First(a => a.Name == W + "p") == paragraph))
                {
                    var hidden = open.Contains(false);
                    if (e.Name == W + "fldSimple")
                    {
                        fields++;
                        (begin, whole) = (e, whole && text.Length == 0 && fields == 1);
                        code.Append(e.Attr("instr"));
                        if (e.ElementsAfterSelf().Any(n => n.Descendants(W + "t").Any()))
                            whole = false;
                        continue;
                    }
                    if (e.Name == W + "fldChar")
                    {
                        switch (e.Attr("fldCharType"))
                        {
                            case "begin":
                                fields++;
                                if (open.Count == 0)
                                    (begin, whole) = (e, whole && text.Length == 0 && fields == 1);
                                else
                                    whole = false;
                                open.Add(false);
                                break;
                            case "separate" when open.Count > 0:
                                open[^1] = true;
                                break;
                            case "end" when open.Count > 0:
                                open.RemoveAt(open.Count - 1);
                                break;
                        }
                        continue;
                    }
                    if (e.Name == W + "instrText")
                    {
                        if (open.Count == 1)
                            code.Append(e.Value);
                        continue;
                    }
                    if (hidden || e.Parent?.Name != W + "r")
                        continue;
                    switch (e.Name.LocalName)
                    {
                        case "t":
                            text.Append(e.Value);
                            whole &= open.Count == 1 || begin?.Name == W + "fldSimple" && e.Ancestors().Contains(begin);
                            language ??= e.Parent.Child("rPr").Child("lang").Val();
                            looks.Add(e.Parent.Element(W + "rPr")?.ToString(SaveOptions.DisableFormatting) ?? "");
                            break;
                        case "noBreakHyphen":
                            text.Append('-');
                            (plain, whole) = (false, false);
                            break;
                        case "rPr" or "lastRenderedPageBreak" or "proofErr":
                            break;
                        default:
                            text.Append(' ');
                            (plain, whole) = (false, false);
                            break;
                    }
                }
            }
            var said = text.ToString();
            var formula = whole && begin != null && FieldFormula.Of(code.ToString()) != null ? new Formula(code.ToString().Trim(), said, language, Original(begin, code.ToString())) : null;
            return (said, plain && looks.Count == 1 && fields == 0, formula);
        }

        /// <summary>The cells an area of a formula names.</summary>
        static IEnumerable<FieldFormula.Area> Areas(FieldFormula.Term term) => term switch
        {
            FieldFormula.Area area => [area],
            FieldFormula.Negated negated => Areas(negated.Of),
            FieldFormula.Pair pair => Areas(pair.Left).Concat(Areas(pair.Right)),
            FieldFormula.Call call => call.Arguments.SelectMany(Areas),
            _ => [],
        };

        static string Name(int row, int cell)
        {
            var column = "";
            for (var c = cell + 1; c > 0; c = (c - 1) / 26)
                column = (char)('A' + (c - 1) % 26) + column;
            return column + (row + 1).ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>The names of cells: a rectangle where they are one in a table without merged cells, else one by one.</summary>
        string? Names(List<(int Row, int Cell)>? cells)
        {
            if (cells is not { Count: > 0 and <= 2000 })
                return null;
            var (top, bottom, first, last) = (cells.Min(c => c.Row), cells.Max(c => c.Row), cells.Min(c => c.Cell), cells.Max(c => c.Cell));
            if (cells.Count == 1)
                return Name(top, first);
            var even = cells.Count == (bottom - top + 1) * (last - first + 1) && rows.All(r => r.Count == rows[0].Count && r.All(c => c.Model.Format.GridSpan <= 1 && c.Model.Format.VerticalMerge == null));
            return even ? Name(top, first) + ":" + Name(bottom, last) : cells.Count <= 60 ? string.Join(">|<", cells.Select(c => Name(c.Row, c.Cell))) : null;
        }

        void Calculate(bool told)
        {
            var live = new Dictionary<(int Row, int Cell), (Formula Formula, string? Written, double Value)>();
            var read = new HashSet<(int Row, int Cell)>();
            for (var r = 0; r < rows.Count; r++)
            {
                for (var c = 0; c < rows[r].Count; c++)
                {
                    if (rows[r][c].Formula is not { } formula)
                        continue;
                    var place = new Place(this, r, c);
                    var term = FieldFormula.Read(FieldFormula.Of(formula.Code)!, culture);
                    var value = term != null ? FieldFormula.Value(term, culture, place)?.Value : null;
                    var right = value != null && FieldFormula.Result(formula.Code, culture, formula.Language, place) == formula.Shown;
                    if (formula.Original != null)
                        live[(r, c)] = (formula, null, right ? value!.Value : FieldFormula.Sum(formula.Shown, culture)?.Value ?? 0);
                    else if (right && OdfCalc.Write(term!, area => Names(FieldFormula.Named(area, culture, place))) is { } written && OdfCalc.Look(formula.Shown, value!.Value, culture, out _) != null)
                        live[(r, c)] = (formula, written, value.Value);
                    else
                        continue;
                    foreach (var cell in term != null ? Areas(term).SelectMany(a => FieldFormula.Named(a, culture, place) ?? []) : [])
                        read.Add(cell);
                }
            }
            foreach (var ((r, c), (formula, written, number)) in live)
            {
                var value = number;
                var said = formula.Original ?? written!;
                var style = OdfCalc.Look(formula.Shown, value, culture, out var share);
                // What others count with is what the cell shows, not what lies behind it.
                if (written != null && read.Contains((r, c)) && FieldFormula.Sum(formula.Shown, culture)?.Value is { } counted && Math.Abs(counted - value) > 1e-9 * Math.Max(1, Math.Abs(value)))
                {
                    var places = style?.Element(OdfNs.Number + "number")?.Attribute(OdfNs.Number + "decimal-places") is { } shown ? (int)shown + (share ? 2 : 0) : 2;
                    said = "ooow:(" + said["ooow:".Length..] + ") round " + places.ToString(CultureInfo.InvariantCulture);
                    value = counted;
                }
                worth[rows[r][c].Model] = new Worth([new XAttribute(OdfNs.Table + "formula", said), new XAttribute(OdfNs.Office + "value-type", share ? "percentage" : "float"), new XAttribute(OdfNs.Office + "value", OdfCalc.Text(value)),
                    new XAttribute(XNamespace.Xmlns + "fs", Wml.Own.NamespaceName), new XAttribute(Wml.Own + "code", formula.Code)], told && formula.Original != null ? null : style, true);
            }
            foreach (var (r, c) in read)
            {
                if (live.ContainsKey((r, c)) || FieldFormula.Sum(rows[r][c].Text, culture)?.Value is not { } counted)
                    continue;
                var share = false;
                var style = told || !rows[r][c].Plain ? null : OdfCalc.Look(rows[r][c].Text, counted, culture, out share);
                worth[rows[r][c].Model] = new Worth([new XAttribute(OdfNs.Office + "value-type", share ? "percentage" : "float"), new XAttribute(OdfNs.Office + "value", OdfCalc.Text(counted))], style, false);
            }
        }
    }
}
