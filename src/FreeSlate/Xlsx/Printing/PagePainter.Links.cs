using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Printing;

// Where the cells of a page lead; the objects on it say so themselves.
sealed partial class PagePainter
{
    /// <summary>
    /// The areas of the page's cells that lead somewhere, by a hyperlink or by the function HYPERLINK: all of them, and what a text
    /// takes of the cells beside its own.
    /// </summary>
    void Links()
    {
        foreach (var link in print.Links)
        {
            if (Target(link.Address, link.Location) is not { } target)
                continue;
            if (link.Range.IsSingleCell)
            {
                Cell(link.Range.Row, link.Range.Column, target, link.Tip);
                continue;
            }
            Areas(link.Range, null, target, link.Tip, null);
            foreach (var ((row, column), reach) in reaches!)
            {
                if (link.Range.Contains(row, column) && Array.BinarySearch(rows, row) is >= 0 and var i)
                    Add(reach.Left, ys[i], reach.Right, ys[i + 1], target, link.Tip, null);
            }
        }
        for (var i = 0; i < rows.Length; i++)
        {
            if (ys[i + 1] <= ys[i] || sheet.Cells.Row(rows[i]) is not { Count: > 0 } line)
                continue;
            for (var k = 0; k < line.Count; k++)
            {
                ref readonly var cell = ref line.Cells[k];
                if (cell.Formula is not { } formula || !formula.Text.Contains("HYPERLINK", StringComparison.OrdinalIgnoreCase))
                    continue;
                var column = cell.Column;
                if (Array.BinarySearch(columns, column) is >= 0 and var j && xs[j + 1] > xs[j] && Led(rows[i], column) is { } target)
                    Cell(rows[i], column, target, null);
            }
        }

        // A cell, a merged one as wide and high as it is, with what its text takes of others.
        void Cell(int row, int column, string target, string? tip) =>
            Areas(sheet.MergedAt(row, column) ?? new RangeRef(new CellRef(row, column)), reaches!.TryGetValue((row, column), out var reach) ? reach : null, target, tip,
                new SheetCell(sheet, row, column));

        void Areas(RangeRef range, (double Left, double Right)? reach, string target, string? tip, SheetCell? cell)
        {
            foreach (var (top, bottom) in Runs(rows, range.Row, range.LastRow, ys))
            {
                foreach (var (from, to) in Runs(columns, range.Column, range.LastColumn, xs))
                {
                    var left = flow.X(from, to - from);
                    var right = left + to - from;
                    if (reach is { } text)
                        (left, right) = (Math.Min(left, text.Left), Math.Max(right, text.Right));
                    Add(left, top, right, bottom, target, tip, cell);
                }
            }
        }

        void Add(double left, double top, double right, double bottom, string target, string? tip, SheetCell? cell)
        {
            if (right <= left || bottom <= top)
                return;
            items.Add(new LinkAreaItem(new TextLink(target, null, string.IsNullOrEmpty(tip) ? null : tip), left * Css, top * Css, (right - left) * Css, (bottom - top) * Css));
            // What a cell says is the text of its link.
            if (Tags != null && cell != null)
                Tell(items.Count - 1, new TagKey(cell));
        }
    }

    /// <summary>The page's lines between two of the sheet, neighbours together, as the places they begin and end at: print titles stand apart from a page's own.</summary>
    static IEnumerable<(double From, double To)> Runs(int[] lines, int first, int last, double[] at)
    {
        for (var i = 0; i < lines.Length; i++)
        {
            if (lines[i] < first || lines[i] > last)
                continue;
            var from = i;
            while (i + 1 < lines.Length && lines[i + 1] == lines[i] + 1 && lines[i + 1] <= last)
                i++;
            yield return (at[from], at[i + 1]);
        }
    }

    /// <summary>What a link leads to: an address with the place there behind a #, or behind one alone a place in the workbook; null for nothing.</summary>
    string? Target(string? address, string? place) =>
        !string.IsNullOrEmpty(address) ? string.IsNullOrEmpty(place) ? address : address + "#" + place
            : LinkPlaces.Name(sheet, place) is { } name ? "#" + name : null;

    /// <summary>
    /// Where the formula of a cell leads in which HYPERLINK makes a link: an address, or behind a # or its own file's name in brackets a
    /// place in the workbook. Null where it leads nowhere or that is not worked out.
    /// </summary>
    string? Led(int row, int column)
    {
        if (sheet.Calculated(row, column) is not { } own || Link(own.Parts.Root) is not { Arguments: [var link, ..] })
            return null;
        var value = sheet.Workbook.Calculator.Evaluate(new ParsedFormula(link, ""), sheet, row, column, own.Kind, null, out _);
        if (value is not { } led || Evaluator.Finish(led.IsArray ? led.Array.First : led).ToCell() is not { IsText: true, Text: { Length: > 0 } text })
            return null;
        if (text[0] == '#')
            return Target(null, text);
        return text[0] != '[' ? text : text.IndexOf(']') is > 0 and var end && text[1..end].Equals(job.FileName, StringComparison.OrdinalIgnoreCase) ? Target(null, text[(end + 1)..]) : null;
    }

    /// <summary>The first HYPERLINK among the functions of a formula.</summary>
    static FunctionNode? Link(Node node) => node switch
    {
        ParenNode paren => Link(paren.Inner),
        UnaryNode unary => Link(unary.Operand),
        PostfixNode postfix => Link(postfix.Operand),
        BinaryNode binary => Link(binary.Left) ?? Link(binary.Right),
        FunctionNode function => Functions.Find(function.Name)?.Name == "HYPERLINK" ? function : function.Arguments.Select(Link).FirstOrDefault(f => f != null),
        _ => null,
    };

    /// <summary>Where one of the page's own cells begins, in points from the page's corner.</summary>
    public (double X, double Y) Begin(int row, int column)
    {
        var (i, j) = (Array.BinarySearch(rows, row), Array.BinarySearch(columns, column));
        return i < 0 || j < 0 ? (0, 0) : (flow.X(xs[j], xs[j + 1] - xs[j]) * Pt, ys[i] * Pt);
    }
}
