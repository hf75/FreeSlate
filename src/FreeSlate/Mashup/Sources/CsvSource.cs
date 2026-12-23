using System.Text;

namespace FreeSlate.Mashup;

/// <summary>Texts as tables (<c>Csv.Document</c>), as Excel's answers show it (questions/m/sources-csv.txt).</summary>
static class CsvSource
{
    public static void Add(LibraryBuilder to) =>
        to.Function("Csv.Document", "(source as any, optional columns as any, optional delimiter as any, optional extraValues as nullable number, optional encoding as nullable number) as table", Document);

    static readonly string[] Options = ["Columns", "Delimiter", "Encoding", "CsvStyle", "QuoteStyle", "ExtraValues", "IncludeByteOrderMark"];

    static MValue Document(Call call)
    {
        // Arguments and options are not the same: quotes count everywhere for the ones and at the beginning of a cell for
        // the others, and with options a cell too many is no error, whatever ExtraValues says there (all measured).
        CsvForm form;
        var extra = TableTools.Extra.Ignore;
        MValue columns, code;
        if (call[1] is MRecord options)
        {
            if (call.Has(2) || call.Has(3) || call.Has(4))
                throw MException.Expression("The options say all there is to say.", options);
            foreach (var name in options.Names)
            {
                if (!Options.Contains(name))
                    throw MException.Expression($"\"{name}\" is no option of Csv.Document; these are: {string.Join(", ", Options)}.", options.Find(name));
            }
            columns = options.Find("Columns") ?? MNull.Value;
            code = options.Find("Encoding") ?? MNull.Value;
            var always = Choice(options, "CsvStyle", 0) == 1;
            // Null says nothing here, but is an error for the other (measured).
            var breaks = options.Find("QuoteStyle") is MNull || Choice(options, "QuoteStyle", 1) == 1;
            form = new CsvForm(options.Find("Delimiter") is { } delimiter ? Single(delimiter) : ",", always, breaks);
        }
        else
        {
            (columns, code) = (call[1], call[4]);
            form = call[2] switch
            {
                MNull => new CsvForm(",", true, true),
                MText text => new CsvForm(text.Text, true, true),
                MList positions => new CsvForm("", true, true, Positions(positions)),
                var other => throw MException.NotOfType(other, MType.Text),
            };
            extra = !call.Has(3) ? TableTools.Extra.Error : call.Whole(3) is var number and >= 0 and <= 2 ? (TableTools.Extra)number
                : throw MException.Expression("The number stands for nothing here: ExtraValues.List, ExtraValues.Error and ExtraValues.Ignore do.", call[3]);
        }

        var contents = call[0];
        CsvReader Open() => new(Characters.Of(contents, () => Code(code)), form);
        Open();
        // Where nothing says how many columns there are, the first row does: a longer one has too many cells.
        var layout = TableTools.Layout(columns, () =>
        {
            var cells = new List<MText?>();
            return Open().Read(cells) ? cells.Count + (extra == TableTools.Extra.List ? 1 : 0) : 0;
        });
        var takesRest = extra == TableTools.Extra.List && layout.Columns.Count > 0;
        if (columns is not MType || takesRest)
        {
            MField[] fields = [.. layout.Row.Fields];
            if (columns is not MType)
                Array.Fill(fields, new MField(MType.Text.Nullable));
            if (takesRest)
                fields[^1] = new MField(MListType.Of(MType.Text), true);
            layout = MTableType.Of(MRecordType.Exactly(layout.Columns, fields, false), layout.Keys);
        }
        return new CsvTable(layout, Open, layout.Columns.Count, extra, null, call.Engine.Cancellation).WithMetadata(new MRecord(("FirstRowMayContainHeaders", MNull.Value)));
    }

    static Encoding Code(MValue code) => code switch
    {
        MNull => Encoding.UTF8,
        MNumber => TextCode.Of(Call.Whole(code)) ?? throw MException.Expression("No text code has the number.", code),
        _ => throw MException.NotOfType(code, MType.Number),
    };

    static int Choice(MRecord options, string name, int usual) => options.Find(name) switch
    {
        null => usual,
        MNumber { Double: 0 } => 0,
        MNumber { Double: 1 } => 1,
        var other => throw MException.Expression($"The value stands for nothing here: {name}.Type says which numbers do.", other),
    };

    static string Single(MValue delimiter) => delimiter is not MText text ? throw MException.NotOfType(delimiter, MType.Text)
        : text.Text.Length == 1 ? text.Text : throw MException.Expression("The delimiter is a single character.", new MRecord(("Value", delimiter)));

    static int[] Positions(MList positions)
    {
        var places = new List<int>();
        foreach (var position in positions.Values)
        {
            if (position is not MNumber number || !number.TryWhole(out var place) || place < 0 || place > int.MaxValue || places.Count > 0 && place < places[^1])
                throw MException.Expression("Positions are whole numbers, none smaller than that before it.", position);
            places.Add((int)place);
        }
        return [.. places];
    }

    /// <summary>
    /// The rows of such a text. A row with more cells than there are columns is an error, but where only some of the columns
    /// are asked for: their cells are what they are (measured with columns selected, removed and taken as a list).
    /// </summary>
    sealed class CsvTable(MTableType layout, Func<CsvReader> open, int count, TableTools.Extra extra, int[]? places, CancellationToken cancel) : MTable(layout), IPicked
    {
        /// <summary>Whether all columns are asked for.</summary>
        readonly bool isWhole = places == null || Enumerable.Range(0, count).All(places.Contains);

        public override IEnumerable<MRecord> Rows
        {
            get
            {
                var (reader, cells, read) = (open(), new List<MText?>(), 0);
                bool[]? wanted = null;
                if (places != null)
                {
                    wanted = new bool[count];
                    foreach (var place in places.Where(p => p >= 0))
                        wanted[place] = true;
                }
                while (reader.Read(cells, wanted))
                {
                    if ((++read & 0x3FF) == 0)
                        cancel.ThrowIfCancellationRequested();
                    yield return Row(cells);
                }
            }
        }

        MRecord Row(List<MText?> cells)
        {
            if (cells.Count > count && count > 0 && extra == TableTools.Extra.Error && isWhole)
                return MRecord.Failed(Columns, MException.Format($"The row has more than {count} cells.", new MRecord(("Count", MNumber.Of(count)))));
            if (places != null)
                return new MRecord(Columns, Array.ConvertAll(places, p => p < 0 ? MNull.Value : p < cells.Count ? (MReference)cells[p]! : MText.Empty));
            var row = new MReference[count];
            var single = extra == TableTools.Extra.List ? count - 1 : count;
            for (var i = 0; i < single; i++)
                row[i] = i < cells.Count ? cells[i]! : MText.Empty;
            if (single >= 0 && single < count)
                row[single] = cells.Count > single ? MList.Of([.. cells.Skip(single).Select(c => (MReference)c!)]) : MList.Empty;
            return new MRecord(Columns, row);
        }

        public override MList Column(int column) =>
            extra == TableTools.Extra.List || places != null ? base.Column(column) : Pick(MTableType.Of(MRecordType.Exactly(MKeys.Of([Columns[column]]), [Layout.Row.Fields[column]], false)), [column])!.Column(0);

        public MTable? Pick(MTableType layout, int[] from) =>
            extra == TableTools.Extra.List ? null : new CsvTable(layout, open, count, extra, places == null ? from : Array.ConvertAll(from, p => p < 0 ? -1 : places[p]), cancel);
    }
}

/// <summary>A source that reads only the columns that are wanted.</summary>
interface IPicked
{
    /// <summary>The table with some of its columns, each named by its place, -1 for a column of nulls; null where it cannot give them itself.</summary>
    MTable? Pick(MTableType layout, int[] places);
}
