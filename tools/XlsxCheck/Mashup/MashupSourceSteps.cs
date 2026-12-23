using System.Text;
using FreeSlate.Mashup;

namespace XlsxCheck.Mashup;

/// <summary>What formulas read through the program that evaluates them: the web, databases, files. The host here gives what it is told to and writes down what it was asked.</summary>
public sealed class MashupSourceSteps : SmallSteps
{
    public override string Name => "m-sources";

    sealed class Host : IMashupHost
    {
        public List<MashupRequest> Asked { get; } = [];
        public List<string> Said { get; } = [];
        public Func<MashupRequest, MashupResponse> Answer { get; set; } = _ => new MashupResponse(Encoding.UTF8.GetBytes("hello")) { Headers = [KeyValuePair.Create("content-type", "Text/Plain; charset=utf-8"), KeyValuePair.Create("X-Own", "1")] };

        public ValueTask<MashupResponse> Send(MashupRequest request, CancellationToken cancel)
        {
            Asked.Add(request);
            return new(Answer(request));
        }

        public ValueTask<byte[]> ReadFile(string path, CancellationToken cancel) => path == @"C:\data\a.csv" ? new("a,b\r\n1,2\r\n"u8.ToArray()) : throw new FileNotFoundException("There is no such file.", path);

        MTable Table(string name)
        {
            Said.Add("read " + name);
            return MashupTables.Of([new("Id", typeof(int), false), new("Name", typeof(string)), new("Since", typeof(DateOnly))], [[1, "Ann", new DateOnly(2024, 1, 2)], [2, null, null]], "Id");
        }

        public ValueTask<MValue> Connect(string function, IReadOnlyList<MValue> arguments, CancellationToken cancel)
        {
            Said.Add($"{function} {string.Join(", ", arguments.Select(a => (a as MText)?.Text ?? "-"))}");
            return function == "Sql.Database" ? new(MashupTables.Database([("dbo", "Customers", () => Table("Customers")), ("dbo", "Orders", () => Table("Orders"))])) : throw IMashupHost.Refused(function);
        }

        public ValueTask<MValue?> NativeQuery(MValue target, string query, MValue parameters, MValue options, CancellationToken cancel)
        {
            Said.Add(query);
            return new(target is MTable ? MashupTables.Of([new("n", typeof(decimal))], [[1.5m]]) : null);
        }
    }

    public override void Run(string folder)
    {
        Web();
        Programs();
    }

    static string Text(MValue value) => ((MText)value).Text;

    static double Number(MValue value) => ((MNumber)value).Double;

    void Web()
    {
        var host = new Host();
        MValue Value(string formula) => new MashupEngine(host).Evaluate(formula);
        Is("nothing is asked before somebody reads", 0, (Value("Web.Contents(\"https://a.test/x\", [Query = [q = \"ä b\"]])"), host.Asked.Count).Count);
        Is("a text", "hello", Text(Value("Text.FromBinary(Web.Contents(\"https://a.test/x?p=1\", [RelativePath = \"y\", Query = [q = \"ä b\"], Headers = [Accept = \"text/x\"]]))")));
        var request = host.Asked[0];
        Is("the address", "https://a.test/x/y?p=1&q=%C3%A4%20b", request.Url);
        Is("the address by which the user gives permission", "https://a.test/x", request.Source);
        Is("the method and the headers", "GET Accept: text/x", $"{request.Method} {string.Join(", ", request.Headers.Select(h => $"{h.Key}: {h.Value}"))}");
        host.Asked.Clear();
        Is("a content is posted", "hello", Text(Value("Text.FromBinary(Web.Contents(\"https://a.test/\", [Content = Text.ToBinary(\"{}\"), Headers = [#\"Content-Type\" = \"application/json\"]]))")));
        Is("as it is", "POST {}", $"{host.Asked[0].Method} {Encoding.UTF8.GetString(host.Asked[0].Content!)}");
        host.Asked.Clear();
        Is("what the answer says it is", "text/plain", Text(Value("Value.Metadata(Web.Contents(\"https://a.test/\"))[Content.Type]")));
        Is("one address read twice", "hellohello", Text(Value("let a = () => Text.FromBinary(Web.Contents(\"https://a.test/\")) in a() & a()")));
        Is("is asked for once in a run", 2, host.Asked.Count);
        Is("but for a formula that wants it anew", 4, (Value("let a = () => Text.FromBinary(Web.Contents(\"https://a.test/\", [IsRetry = true])) in a() & a()"), host.Asked.Count).Count);
        host.Answer = asked => new MashupResponse([], 404) { Reason = asked.Url.EndsWith('n') ? null : "Gone Away" };
        Is("the status of an error", "404 Gone Away", Text(Value("try Text.FromBinary(Web.Contents(\"https://a.test/\")) catch (e) => Text.From(e[Message.Parameters]{1}) & \" \" & e[Message.Parameters]{2}")));
        Is("a status without words", "NotFound", Text(Value("try Text.FromBinary(Web.Contents(\"https://a.test/n\")) catch (e) => e[Message.Parameters]{2}")));
        Is("a status the formula looks at", 404.0, Number(Value("Value.Metadata(Web.Contents(\"https://a.test/\", [ManualStatusHandling = {404}]))[Response.Status]")));
        host.Answer = _ => new MashupResponse([], 401);
        Refused<MException>("who asks has to be known", () => Value("try Text.FromBinary(Web.Contents(\"https://a.test/\")) otherwise 1"));
        host.Answer = _ => throw new HttpRequestException(HttpRequestError.NameResolutionError, "Nobody is there.");
        Is("nobody at the address", "DataSource.Error", Text(Value("(try Text.FromBinary(Web.Contents(\"https://a.test/\")))[Error][Reason]")));
        Is("a program that gives nothing", "DataSource.Error", Text(new MashupEngine().Evaluate("(try Text.FromBinary(Web.Contents(\"https://a.test/\")))[Error][Reason]")));
        Is("a page", 2.0, Number(Of("<table><tr><th>a</th></tr><tr><td>1</td></tr><tr><td>2</td></tr></table>", "Table.RowCount(Web.Page(Web.Contents(\"https://a.test/\")){0}[Data])")));
        Is("values as JSON", 3.0, Number(Of("{\"a\": [1, 2]}", "List.Sum(Json.Document(Web.Contents(\"https://a.test/\"))[a])")));

        MValue Of(string content, string formula)
        {
            host.Answer = _ => new MashupResponse(Encoding.UTF8.GetBytes(content));
            return Value(formula);
        }
    }

    void Programs()
    {
        var host = new Host();
        MValue Value(string formula) => new MashupEngine(host).Evaluate(formula);
        Is("a table of a database", "Ann", Text(Value("let Source = Sql.Database(\"server\", \"sales\"), Customers = Source{[Schema = \"dbo\", Item = \"Customers\"]}[Data] in Customers{[Id = 1]}[Name]")));
        Is("only this one was read", "Sql.Database server, sales, -; read Customers", string.Join("; ", host.Said));
        Is("the types of its columns", "Int32.Type, Text.Type, Date.Type", Text(Value("Text.Combine(Table.Schema(Sql.Database(\"server\", \"sales\"){0}[Data])[TypeName], \", \")")));
        Is("what a cell without a value is", true, Value("Sql.Database(\"server\", \"sales\"){0}[Data]{1}[Name] = null") is MLogical { IsTrue: true });
        host.Said.Clear();
        Is("a query in the language of the source", 1.5, Number(Value("Value.NativeQuery(Sql.Database(\"server\", \"sales\"), \"select 1.5 as n\"){0}[n]")));
        Is("as it is written", "select 1.5 as n", host.Said[^1]);
        Refused<MException>("a source the program has nothing for", () => Value("Table.RowCount(Oracle.Database(\"server\"))"));
        Is("a file", "2", Text(Value("Table.PromoteHeaders(Csv.Document(File.Contents(\"C:\\data\\a.csv\"), [Delimiter = \",\", Columns = 2, Encoding = 1252, QuoteStyle = QuoteStyle.None])){0}[b]")));
        Is("a file that is not there", "DataSource.NotFound", Text(Value("(try Csv.Document(File.Contents(\"C:\\data\\b.csv\")){0})[Error][Reason]")));
        Refused<MException>("what is not there yet says so", () => Value("OData.Feed(\"https://a.test/\")"));
    }
}
