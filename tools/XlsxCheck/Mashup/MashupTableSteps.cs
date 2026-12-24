using System.Globalization;
using System.Text;
using FreeSlate.Mashup;

namespace XlsxCheck.Mashup;

/// <summary>Queries as the editor of Power Query writes them, over tables of many rows: what they give is reckoned here in another way.</summary>
public sealed class MashupTableSteps : SmallSteps
{
    public override string Name => "m-tables";

    const int Many = 50_000;

    static readonly string[] Places = ["North", "East", "South", "West", "Middle"];

    /// <summary>A file of orders: number, place, day, amount as the German write it; every seventh place is left out.</summary>
    static (int Number, string? Place, DateOnly Day, decimal? Amount) Order(int i) =>
        (i + 1, i % 7 == 6 ? null : Places[i * 31 % 5], new DateOnly(2023, 1, 1).AddDays(i * 17 % 730), i % 1000 == 999 ? null : (i * 7919L % 100_000) / 100m);

    sealed class Host : IMashupHost
    {
        public string Region => "de-DE";
        public int Read { get; private set; }

        public ValueTask<byte[]> ReadFile(string path, CancellationToken cancel)
        {
            Read++;
            var text = new StringBuilder("Number;Place;Day;Amount\r\n");
            for (var i = 0; i < Many; i++)
            {
                var (number, place, day, amount) = Order(i);
                text.Append(CultureInfo.InvariantCulture, $"{number};{place};{day:dd.MM.yyyy};{amount?.ToString("0.00", CultureInfo.InvariantCulture).Replace('.', ',')}\r\n");
            }
            return new(Encoding.UTF8.GetBytes(text.ToString()));
        }
    }

    const string Orders = """
        let
            Source = Csv.Document(File.Contents("C:\data\orders.csv"),[Delimiter=";", Columns=4, Encoding=65001, QuoteStyle=QuoteStyle.None]),
            #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
            #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Number", Int64.Type}, {"Place", type text}, {"Day", type date}, {"Amount", type number}}),
            #"Replaced Value" = Table.ReplaceValue(#"Changed Type","",null,Replacer.ReplaceValue,{"Place"}),
            #"Filled Down" = Table.FillDown(#"Replaced Value",{"Place"})
        in
            #"Filled Down"
        """;

    public override void Run(string folder)
    {
        var host = new Host();
        var section = new MashupSection();
        section.Add("Orders", Orders);
        section.Add("Places", "#table(type table [Place = text, Country = text], {{\"North\", \"A\"}, {\"East\", \"A\"}, {\"South\", \"B\"}, {\"West\", \"B\"}})");
        var engine = new MashupEngine(host);
        engine.Load(section);

        // The same rows, by other means.
        var rows = new List<(int Number, string Place, DateOnly Day, double? Amount)>();
        for (var i = 0; i < Many; i++)
        {
            var (number, place, day, amount) = Order(i);
            rows.Add((number, place ?? rows[^1].Place, day, (double?)amount));
        }

        Is("rows of a file", (double)Many, Number("Table.RowCount(Orders)"));
        Is("the types of its columns", "Int64.Type, Text.Type, Date.Type, Number.Type", Text("Text.Combine(Table.Schema(Orders)[TypeName], \", \")"));
        Is("filtered and added up", Math.Round(rows.Where(r => r.Place == "East" && r.Amount > 500).Sum(r => r.Amount!.Value), 2),
            Math.Round(Number("List.Sum(Table.SelectRows(Orders, each ([Place] = \"East\") and [Amount] > 500)[Amount])"), 2));
        Is("grouped", string.Join("; ", rows.GroupBy(r => r.Place).Select(g => string.Create(CultureInfo.InvariantCulture, $"{g.Key} {g.Count()} {g.Sum(r => r.Amount ?? 0):0.00}"))),
            Text("Text.Combine(List.Transform(Table.ToRows(Table.Group(Orders, {\"Place\"}, {{\"Count\", each Table.RowCount(_), Int64.Type}, {\"Sum\", each List.Sum([Amount]), type nullable number}})), each _{0} & \" \" & Text.From(_{1}) & \" \" & Number.ToText(_{2}, \"0.00\", \"en-US\")), \"; \")"));
        var sorted = rows.OrderByDescending(r => r.Amount ?? -1).ThenBy(r => r.Number).Take(3).Select(r => r.Number);
        Is("sorted by two columns", string.Join(" ", sorted), Text("Text.Combine(List.Transform(Table.FirstN(Table.Sort(Orders,{{\"Amount\", Order.Descending}, {\"Number\", Order.Ascending}}),3)[Number], Text.From), \" \")"));
        Is("joined with another query and expanded", (double)rows.Count(r => r.Place is "South" or "West"),
            Number("let Merged = Table.NestedJoin(Orders, {\"Place\"}, Places, {\"Place\"}, \"Places\", JoinKind.LeftOuter), Expanded = Table.ExpandTableColumn(Merged, \"Places\", {\"Country\"}, {\"Places.Country\"}) in Table.RowCount(Table.SelectRows(Expanded, each ([Places.Country] = \"B\")))"));
        Is("what the join does not find", (double)rows.Count(r => r.Place == "Middle"), Number("Table.RowCount(Table.NestedJoin(Orders, {\"Place\"}, Places, {\"Place\"}, \"Places\", JoinKind.LeftAnti))"));
        Is("months across, places down", Math.Round(rows.Where(r => r.Place == "West" && r.Day.Month == 3).Sum(r => r.Amount ?? 0), 2), Math.Round(Number("""
            let
                #"Extracted Month" = Table.TransformColumns(Table.SelectColumns(Orders,{"Place", "Day", "Amount"}),{{"Day", Date.Month, Int64.Type}}),
                #"Changed Type" = Table.TransformColumnTypes(#"Extracted Month", {{"Day", type text}}),
                #"Pivoted Column" = Table.Pivot(#"Changed Type", List.Distinct(#"Changed Type"[Day]), "Day", "Amount", List.Sum)
            in
                #"Pivoted Column"{[Place="West"]}[3]
            """), 2));
        Is("the file is read once for each query that asks", true, host.Read <= 20);
        Is("a table held as text", "x, 2, y, 3", Text("let Source = Table.FromRows(Json.Document(Binary.Decompress(Binary.Compress(Text.ToBinary(\"[[\"\"x\"\",\"\"2\"\"],[\"\"y\"\",\"\"3\"\"]]\"), Compression.Deflate), Compression.Deflate)), let _t = ((type nullable text) meta [Serialized.Text = true]) in type table [a = _t, b = _t]) in Text.Combine(List.Combine(Table.ToRows(Source)), \", \")"));

        double Number(string formula) => ((MNumber)engine.Evaluate(formula)).Double;

        string Text(string formula) => ((MText)engine.Evaluate(formula)).Text;
    }
}
