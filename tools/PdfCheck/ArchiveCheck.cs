using System.Text;
using System.Text.Json;
using FreeSlate;

/// <summary>Writes files for archives: archive &lt;source&gt; &lt;new.pdf&gt; [&lt;request file&gt;], archive-each &lt;list&gt; &lt;directory&gt;. A request has the entries Part, Level, Language, Press and Password.</summary>
static class ArchiveCheck
{
    sealed record Request(int? Part,string? Level,string? Language,string? Press,string? Password);

    static readonly JsonSerializerOptions Shape = new() { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping };

    static object Write(string source,string target,Request request)
    {
        using var session = PdfEditSession.Open(source,request.Password);
        var report = session.SaveArchive(target,new()
        {
            Part = request.Part,Level = request.Level is { } level ? Enum.Parse<PdfArchiveLevel>(level) : null,Tags = request.Language is { } language ? new() { Language = language } : null,
            PressProfile = request.Press is { } press ? File.ReadAllBytes(press) : null
        });
        if (session.Steps.Count != 0) throw new InvalidOperationException("The document that is open has changed.");
        string[] Said(IReadOnlyList<PdfArchiveNote> notes) => notes.Select(n => $"{n.Topic}{(n.Page is int page ? " "+page : "")}: {n.Text}").ToArray();
        return new { report.Part,Level = report.Level.ToString(),report.Conforms,Changes = Said(report.Changes),Problems = Said(report.Problems) };
    }

    internal static int One(string[] args)
    {
        var request = args.Length > 3 ? JsonSerializer.Deserialize<Request>(File.ReadAllText(args[3]))! : new(null,null,null,null,null);
        try { Console.WriteLine(JsonSerializer.Serialize(Write(args[1],args[2],request),Shape)); }
        catch (Exception e) when (e is InvalidDataException or NotSupportedException or UnauthorizedAccessException or InvalidOperationException or ArgumentException)
        {
            Console.Error.WriteLine($"{e.GetType().Name}: {e.Message}");
            return 2;
        }
        return 0;
    }

    /// <summary>One line for each file of a list: its name, what has become of it and how long it took.</summary>
    internal static int Each(string[] args)
    {
        Directory.CreateDirectory(args[2]);
        var output = new StringBuilder();
        foreach (var (i,source) in File.ReadAllLines(args[1]).Where(l => l.Length != 0).Index())
        {
            string target = Path.Combine(args[2],$"{i:0000}.pdf");
            var clock = System.Diagnostics.Stopwatch.StartNew();
            object result;
            try { result = Write(source,target,new(null,args.Length > 3 ? args[3] : null,null,null,null)); }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or UnauthorizedAccessException or InvalidOperationException or ArgumentException) { result = new { Error = e.GetType().Name+": "+e.Message }; }
            catch (Exception e) { result = new { Error = e.ToString() }; }
            Console.WriteLine(JsonSerializer.Serialize(new { Source = source,Name = Path.GetFileName(target),Milliseconds = clock.ElapsedMilliseconds,Result = result },Shape));
            Console.Out.Flush();
        }
        return 0;
    }
}
