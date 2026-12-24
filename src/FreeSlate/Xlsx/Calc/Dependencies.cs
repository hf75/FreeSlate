using System.Runtime.InteropServices;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// Which formulas read which cells, as their texts name them: asked with a cell that changed, it names the formulas to be
/// calculated anew. A formula's cells and ranges are found without calculating it; what can only be known by that
/// (OFFSET, INDIRECT) is Excel's list of functions calculated every time, whose formulas are listed apart.
/// Formulas are only added: one that is gone or changed is still named by what it read before, and whoever asks looks
/// whether the cell holds a formula still. When that has grown too much the index is built anew.
/// </summary>
sealed class Dependencies
{
    readonly Calculator calc;
    readonly Workbook book;
    readonly Evaluator evaluator;
    readonly Dictionary<Worksheet, Readers> sheets = [];
    readonly List<Readers> numbered = [];

    // The formulas that read a cell or a range, chained: the first link is where the cell or range is kept, 0 ends.
    long[] readers = new long[1024];
    int[] next = new int[1024];
    int used = 1;

    /// <summary>The formulas calculated every time.</summary>
    public readonly List<long> Always = [];

    /// <summary>The formulas whose results depend on which rows are hidden (SUBTOTAL, AGGREGATE).</summary>
    public readonly List<long> Hiding = [];

    /// <summary>The formulas that ask cubes.</summary>
    public readonly List<long> Cubes = [];

    readonly int built;

    /// <summary>The number of links from a cell or range to a formula.</summary>
    public int Links => used;

    /// <summary>Whether so many formulas were added since the index was built that it is better built anew.</summary>
    public bool Outgrown => used > 2L * built + 100_000;

    public Dependencies(Calculator calc)
    {
        this.calc = calc;
        book = calc.Book;
        evaluator = new Evaluator(calc);
        foreach (var sheet in book.Sheets)
        {
            if (!sheet.HasCells)
                continue;
            sheet.Load();
            var cells = sheet.Cells;
            for (var r = 0; r < cells.RowCount; r++)
            {
                if (cells.Row(r) is not { } row)
                    continue;
                foreach (ref readonly var cell in row.Cells)
                {
                    if (cell.HasFormula)
                        Add(sheet, r, cell.Column, cell.Formula!);
                }
            }
            foreach (var table in sheet.DataTables.Values)
                Add(sheet, table);
        }
        built = used;
    }

    /// <summary>What is read of one sheet.</summary>
    public sealed class Readers(Worksheet sheet, int number)
    {
        public readonly Worksheet Sheet = sheet;
        public readonly int Number = number;

        /// <summary>The cells read one by one, by key, with the first link of their chains.</summary>
        public readonly Dictionary<long, int> Cells = [];

        public readonly Dictionary<RangeRef, Area> Areas = [];

        /// <summary>Ranges by the tiles of 128 rows and 8 columns they lie on, long ones of few columns by their columns, and the rest.</summary>
        public readonly Dictionary<int, List<Area>> Tiles = [], Columns = [];
        public readonly List<Area> Wide = [];
    }

    /// <summary>A range some formulas read.</summary>
    public sealed class Area(RangeRef range)
    {
        public readonly RangeRef Range = range;
        public int First;

        /// <summary>The run that found the range last: its formulas need to be marked only once in it.</summary>
        public int Run;
    }

    public Readers Of(Worksheet sheet)
    {
        if (!sheets.TryGetValue(sheet, out var found))
        {
            sheets[sheet] = found = new Readers(sheet, numbered.Count);
            numbered.Add(found);
        }
        return found;
    }

    public (Readers Sheet, int Row, int Column) Place(long reader) => (numbered[(int)(reader >> 34)], (int)(reader >> 14) & (Grid.Rows - 1), (int)reader & (Grid.Columns - 1));

    /// <summary>A link of a chain: the formula and the next link.</summary>
    public (long Reader, int Next) Link(int link) => (readers[link], next[link]);

    static int Tile(int row, int column) => (row >> 7) << 11 | column >> 3;

    /// <summary>Adds what the formula of a cell reads.</summary>
    public void Add(Worksheet sheet, int row, int column, Formula formula)
    {
        if (FormulaText.Parts(formula) is not { } parts)
            return;
        var reads = What(parts);
        var reader = (long)Of(sheet).Number << 34 | Grid.Key(row, column);
        if (reads.Always)
            Always.Add(reader);
        if (reads.Hiding)
            Hiding.Add(reader);
        if (reads.Cubes)
            Cubes.Add(reader);
        foreach (var item in reads.Items)
        {
            if (Resolve(item, sheet, row, column) is not { } place)
                continue;
            if (place.Last == null)
                Read(Of(place.Sheet), place.Range, reader);
            else
            {
                for (var i = Math.Min(place.Sheet.Index, place.Last.Index); i <= Math.Max(place.Sheet.Index, place.Last.Index); i++)
                {
                    if (book.Sheets[i].HasCells)
                        Read(Of(book.Sheets[i]), place.Range, reader);
                }
            }
        }
        foreach (var (from, to) in reads.Joined)
        {
            // The rectangle around whatever the two sides may name: A1:INDEX(C:C,5) lies in A:C.
            (Worksheet Sheet, RangeRef Range)? around = null;
            for (var i = from; i < to; i++)
            {
                if (Resolve(reads.Items[i], sheet, row, column) is not { Last: null } place || around != null && around.Value.Sheet != place.Sheet)
                    continue;
                around = (place.Sheet, around?.Range.Union(place.Range) ?? place.Range);
            }
            if (around is { } area)
                Read(Of(area.Sheet), area.Range, reader);
        }
    }

    /// <summary>Adds what a data table reads: the values and formulas at its head and side, and the cells these values are put into.</summary>
    public void Add(Worksheet sheet, DataTable table)
    {
        var (readers, range) = (Of(sheet), table.Range);
        var reader = (long)readers.Number << 34 | Grid.Key(range.Row, range.Column);
        if (range.Row > 0)
            Read(readers, new RangeRef(range.Row - 1, range.Column, range.Row - 1, range.LastColumn), reader);
        // With two input cells the formula stands in the corner.
        if (range.Column > 0)
            Read(readers, new RangeRef(table.TwoDimensional && range.Row > 0 ? range.Row - 1 : range.Row, range.Column - 1, range.LastRow, range.Column - 1), reader);
        foreach (var input in (string?[])[table.Input1, table.Input2])
        {
            if (input != null && CellRef.TryParse(input, out var at) && at.IsValid)
                Read(readers, new RangeRef(at.Row, at.Column, at.Row, at.Column), reader);
        }
    }

    void Read(Readers sheet, RangeRef range, long reader)
    {
        if (range.IsSingleCell)
        {
            ref var first = ref CollectionsMarshal.GetValueRefOrAddDefault(sheet.Cells, Grid.Key(range.Row, range.Column), out _);
            first = Chain(reader, first);
            return;
        }
        if (!sheet.Areas.TryGetValue(range, out var area))
        {
            sheet.Areas[range] = area = new Area(range);
            var (top, bottom, left, right) = (range.Row >> 7, range.LastRow >> 7, range.Column >> 3, range.LastColumn >> 3);
            if ((bottom - top + 1L) * (right - left + 1) <= 8)
            {
                for (var r = top; r <= bottom; r++)
                {
                    for (var c = left; c <= right; c++)
                        Put(sheet.Tiles, r << 11 | c, area);
                }
            }
            else if (range.Columns <= 8)
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                    Put(sheet.Columns, c, area);
            }
            else
                sheet.Wide.Add(area);
        }
        area.First = Chain(reader, area.First);

        static void Put(Dictionary<int, List<Area>> lists, int key, Area area)
        {
            if (!lists.TryGetValue(key, out var list))
                lists[key] = list = [];
            list.Add(area);
        }
    }

    int Chain(long reader, int first)
    {
        // The same formula once more, which names the cell twice.
        if (first != 0 && readers[first] == reader)
            return first;
        if (used == readers.Length)
        {
            Array.Resize(ref readers, used * 2);
            Array.Resize(ref next, used * 2);
        }
        (readers[used], next[used]) = (reader, first);
        return used++;
    }

    /// <summary>The ranges read that a cell lies in, but for those another cell was found in during the run.</summary>
    public int Around(Readers sheet, int row, int column, int run, List<Area> found)
    {
        var looked = 0;
        if (sheet.Tiles.TryGetValue(Tile(row, column), out var tile))
            Look(tile);
        if (sheet.Columns.TryGetValue(column, out var columns))
            Look(columns);
        Look(sheet.Wide);
        return looked;

        void Look(List<Area> areas)
        {
            looked += areas.Count;
            foreach (var area in areas)
            {
                if (area.Run == run || !area.Range.Contains(row, column))
                    continue;
                area.Run = run;
                found.Add(area);
            }
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // What a formula reads

    /// <summary>A reference as a formula writes it: cells, or a part of a table.</summary>
    readonly record struct Item(RefNode? Cells, Worksheet? Sheet, Worksheet? Last, StructuredReference? Table);

    sealed class Reads
    {
        public readonly List<Item> Items = [];

        /// <summary>The items on the two sides of a colon that is worked out as the formula is calculated.</summary>
        public readonly List<(int From, int To)> Joined = [];
        public bool Always, Hiding, Cubes;
    }

    // Cells filled with one formula have it in common; the last formulas seen are remembered for them.
    readonly Dictionary<ParsedFormula, Reads> known = [];

    Reads What(ParsedFormula formula)
    {
        if (known.TryGetValue(formula, out var reads))
            return reads;
        if (known.Count >= 4096)
            known.Clear();
        known[formula] = reads = new Reads();
        Collect(formula.Root, reads, 0);
        return reads;
    }

    void Collect(Node root, Reads reads, int depth)
    {
        var stack = new Stack<Node>();
        stack.Push(root);
        while (stack.TryPop(out var node))
        {
            switch (node)
            {
                case RefNode reference:
                    if (reference.Sheet is not { IsActive: false } prefix)
                        reads.Items.Add(new Item(reference, null, null, null));
                    else if (prefix.Book == "0" && prefix.First != null && book.Sheet(prefix.First) is { HasCells: true } own)
                        reads.Items.Add(new Item(reference, own, null, null));
                    else if (prefix.Book == null && calc.Sheets(prefix, out var first, out var last))
                        reads.Items.Add(new Item(reference, first, last, null));
                    break;
                case TableRefNode table:
                    if (StructuredReference.Parse(table.Table, table.Specifier) is { } structured)
                        reads.Items.Add(new Item(null, null, null, structured));
                    break;
                case NameNode name:
                    Named(name, reads, depth);
                    break;
                case FunctionNode function:
                    var known = Functions.Find(function.Name);
                    reads.Always |= known == null ? !calc.IsMacro(function.Name) : known.Is(FunctionFlags.Volatile) || ReadsMore(known, function.Arguments);
                    reads.Hiding |= known?.Name is "SUBTOTAL" or "AGGREGATE";
                    reads.Cubes |= known != null && known.Is(FunctionFlags.Cube);
                    foreach (var argument in function.Arguments)
                        stack.Push(argument);
                    break;
                case CallNode call:
                    stack.Push(call.Target);
                    foreach (var argument in call.Arguments)
                        stack.Push(argument);
                    break;
                case BinaryNode { Op: BinaryOp.Range } join when depth < DeepestName:
                    var from = reads.Items.Count;
                    Collect(join.Left, reads, depth + 1);
                    Collect(join.Right, reads, depth + 1);
                    reads.Joined.Add((from, reads.Items.Count));
                    break;
                case BinaryNode binary:
                    stack.Push(binary.Left);
                    stack.Push(binary.Right);
                    break;
                case UnaryNode unary:
                    stack.Push(unary.Operand);
                    break;
                case PostfixNode postfix:
                    stack.Push(postfix.Operand);
                    break;
                case ParenNode paren:
                    stack.Push(paren.Inner);
                    break;
            }
        }
    }

    /// <summary>
    /// Whether a function reads cells its arguments do not name: those of a pivot table, and those SUMIF and AVERAGEIF
    /// add up where the range of the third argument has another size than that of the first.
    /// </summary>
    static bool ReadsMore(Function function, Node[] arguments) => function.Name switch
    {
        "GETPIVOTDATA" => true,
        "SUMIF" or "AVERAGEIF" when arguments.Length > 2 => !(arguments[0] is RefNode tested && arguments[2] is RefNode added && tested.Resolve(1000, 100) is var a
            && added.Resolve(1000, 100) is var b && a.Rows == b.Rows && a.Columns == b.Columns),
        _ => false,
    };

    /// <summary>How deep names may refer to names.</summary>
    const int DeepestName = 64;

    void Named(NameNode node, Reads reads, int depth)
    {
        if (node.Sheet?.Book is not (null or "0") || depth >= DeepestName)
            return;
        // A name of the formula's own sheet may stand before the workbook's: the sheets that have one are asked, too.
        foreach (var name in book.Names)
        {
            if (string.Equals(name.Name, node.Name, StringComparison.OrdinalIgnoreCase) && name.Parts is { } parts)
                Collect(parts.Root, reads, depth + 1);
        }
        if (node.Sheet == null && book.Tables[node.Name] is { } table)
            reads.Items.Add(new Item(null, null, null, new StructuredReference { Table = table.Name }));
    }

    (Worksheet Sheet, Worksheet? Last, RangeRef Range)? Resolve(in Item item, Worksheet sheet, int row, int column)
    {
        if (item.Cells is { } cells)
            return (item.Sheet ?? sheet, item.Last, cells.Resolve(row, column));
        evaluator.Begin(sheet, row, column, FormulaKind.Plain);
        return item.Table!.Resolve(evaluator) is { IsReference: true, Reference: var place } ? (place.Sheet, null, place.Range) : null;
    }

    /// <summary>The cells whose formulas name a cell, those among them that did once.</summary>
    public List<(Worksheet Sheet, int Row, int Column)> Dependents(Worksheet sheet, int row, int column)
    {
        var (list, readers) = (new List<(Worksheet, int, int)>(), Of(sheet));
        if (readers.Cells.TryGetValue(Grid.Key(row, column), out var first))
            Follow(first);
        foreach (var area in readers.Areas.Values)
        {
            if (area.Range.Contains(row, column))
                Follow(area.First);
        }
        return list;

        void Follow(int link)
        {
            while (link != 0)
            {
                (var reader, link) = Link(link);
                var (from, r, c) = Place(reader);
                if (from.Sheet.Index >= 0)
                    list.Add((from.Sheet, r, c));
            }
        }
    }

    /// <summary>The cells and ranges a cell's formula names, in no order.</summary>
    public List<(Worksheet Sheet, RangeRef Range)> Precedents(Worksheet sheet, int row, int column, Formula formula)
    {
        var list = new List<(Worksheet, RangeRef)>();
        if (FormulaText.Parts(formula) is not { } parts)
            return list;
        foreach (var item in What(parts).Items)
        {
            if (Resolve(item, sheet, row, column) is not { } place)
                continue;
            for (var i = place.Sheet.Index; i <= (place.Last ?? place.Sheet).Index; i++)
            {
                if (!list.Contains((book.Sheets[i], place.Range)))
                    list.Add((book.Sheets[i], place.Range));
            }
        }
        return list;
    }
}
