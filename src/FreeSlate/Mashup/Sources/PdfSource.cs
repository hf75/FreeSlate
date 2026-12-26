using FreeSlate.Pdf;

namespace FreeSlate.Mashup;

/// <summary>The pages of a PDF and the tables on them, as Excel's answers show them (questions/m/sources-pdf.txt).</summary>
static class PdfSource
{
    const string OfFile = "table [Id = text, Name = text, Kind = text, Data = table] key Id";

    static readonly MTableType Parts = (MTableType)LibraryBuilder.Type(OfFile).WithMetadata(new MRecord(
        ("NavigationTable.NameColumn", MText.Of("Name")), ("NavigationTable.DataColumn", MText.Of("Data")), ("NavigationTable.KindColumn", MText.Of("Kind"))));

    public static void Add(LibraryBuilder to) =>
        to.Function("Pdf.Tables", "(pdf as binary, optional options as nullable [optional Implementation = nullable text, optional StartPage = nullable Int32.Type, optional EndPage = nullable Int32.Type, " +
            $"optional MultiPageTables = nullable logical, optional EnforceBorderLines = nullable logical]) as {OfFile}", c =>
        {
            var options = Options(c[1] as MRecord ?? MRecord.Empty);
            var bytes = c.Bytes(0);
            return new PartsTable(Read(() => PdfDocument.Open(new MemoryStream(bytes))).FindTables(options), c.Engine.Cancellation);
        });

    static PdfTableOptions Options(MRecord given)
    {
        var (gaps, first, last, joins, keeps) = (false, 1, (int?)null, true, false);
        foreach (var name in given.Names)
        {
            var value = given[name];
            if (name is not ("Implementation" or "StartPage" or "EndPage" or "MultiPageTables" or "EnforceBorderLines"))
                throw MException.Expression($"There is no option \"{name}\" here.");
            if (value is MNull)
                continue;
            switch (name)
            {
                case "Implementation":
                    // The oldest way, which is that of who says none, sees a space only where the file has a sign for it.
                    gaps = value is MText { Text: "1.0" or "1.1" or "1.2" or "1.3" } way ? way.Text != "1.0" : throw MException.Expression("There is no such implementation.");
                    break;
                case "StartPage":
                    first = Page(value);
                    break;
                case "EndPage":
                    last = Page(value);
                    break;
                case "MultiPageTables":
                    joins = IsTrue(value);
                    break;
                default:
                    keeps = IsTrue(value);
                    break;
            }
        }
        if (last < first)
            throw MException.Expression("The last page comes before the first.");
        return new() { FirstPage = first, LastPage = last, ReadsGapsAsSpaces = gaps, JoinsPages = joins, KeepsBorders = keeps };

        static int Page(MValue value) => value is not MNumber number ? throw MException.Expression("The number of a page is asked for.")
            : !number.TryWhole(out var page) || page != (int)page ? throw MException.Expression("The number is none of a page.", value)
            : page >= 1 ? (int)page : throw MException.Expression("The number is none of a page.");
        static bool IsTrue(MValue value) => value is MLogical logical ? logical.IsTrue : throw MException.Expression("The option is true or false.");
    }

    /// <summary>What a damaged file, one that is no PDF or one with a password answers is an error of the source.</summary>
    static T Read<T>(Func<T> read)
    {
        try
        {
            return read();
        }
        catch (Exception error) when (error is InvalidDataException or FormatException or NotSupportedException or UnauthorizedAccessException or IOException)
        {
            throw new MException("DataSource.Error", error.Message);
        }
    }

    /// <summary>What is found, read as far as somebody asks and found by its Id.</summary>
    sealed class PartsTable(IEnumerable<PdfTable> found, CancellationToken cancel) : MTable(Parts), IKeyed
    {
        readonly List<MRecord> read = [];
        readonly IEnumerator<PdfTable> rest = found.GetEnumerator();

        public override IEnumerable<MRecord> Rows
        {
            get
            {
                for (var i = 0; At(i) is { } row; i++)
                    yield return row;
            }
        }

        public override MRecord? At(int index)
        {
            while (index >= read.Count)
            {
                cancel.ThrowIfCancellationRequested();
                if (!Read(rest.MoveNext))
                    return null;
                var part = rest.Current;
                read.Add(new MRecord(Columns, MText.Of(part.Id), MText.Of(part.Name), MText.Of(part.IsPage ? "Page" : "Table"), Contents(part)));
            }
            return index < 0 ? null : read[index];
        }

        public bool TryFind(MRecord key, bool optional, out MRecord? row)
        {
            row = null;
            if (key.Names.Count != 1 || key.Option("Id") is not { } id)
                return false;
            row = Rows.FirstOrDefault(r => MOperators.Equal(r[0].Value, id));
            return row != null || optional ? true : throw MException.Expression("The file has no such page or table.", new MRecord(("Key", key), ("Table", this)));
        }

        static MTable Contents(PdfTable part)
        {
            var keys = TableTools.Numbered(part.Rows.Count > 0 ? part.Rows[0].Count : 0);
            var text = LibraryBuilder.Type("nullable text");
            var layout = MTableType.Of(MRecordType.Of(keys, [.. Enumerable.Repeat(text, keys.Count)]));
            // Excel notes that the types were not looked for, and that the first row may be names.
            return (MTable)MTable.Of(layout, [.. part.Rows.Select(r => new MRecord(keys, [.. r.Select(cell => (MReference)(cell == null ? MNull.Value : MText.Of(cell)))]))])
                .WithMetadata(new MRecord(("ShouldInferTableType", MNull.Value), ("FirstRowMayContainHeaders", MNull.Value)));
        }
    }
}
