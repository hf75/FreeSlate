using System.Text.Json;
using FreeSlate;

static class CompatibilityCheck
{
    internal static int Run(string[] args,Func<string,PdfDocument> open)
    {
        int read=0;
        try
        {
            var failure=args.ElementAtOrDefault(2);
            ReadOnlyMemory<byte> Acquire() => failure switch
            {
                "--io" => throw new IOException(),
                "--memory" => throw new OutOfMemoryException(),
                "--cancel" => throw new OperationCanceledException(),
                "--policy" => throw new NotSupportedException(),
                _ => throw new InvalidOperationException()
            };
            using var stream=failure is "--io" or "--memory" or "--cancel" or "--policy"
                ? File.OpenRead(args[1]) : null;
            using var document=stream==null ? open(args[1]) :
                PdfDocument.OpenWithExternalStreams(stream,[PdfExternalStream.FromProvider(10,0,Acquire)]);
            if (document.PageCount>20) throw new ArgumentException();
            var reader=document.BeginCompatibilityReading();
            var rows=new List<object>();
            foreach (int i in Enumerable.Range(1,document.PageCount).Append(Math.Min(2,document.PageCount)))
            {
                var page=reader.ReadPage(i);
                read++;
                rows.Add(new {page.Number,page.Complete,page.UnsupportedFeature,page.Notice,
                    Rendered=page.Result?.Scene.Number});
            }
            if (failure=="--ordinary") document.ReadPage(2);
            Console.WriteLine(JsonSerializer.Serialize(new{reader.OpeningNotice,reader.FirstError,
                reader.IncompletePageCount,Pages=rows}));
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"{ex.GetType().Name} after {read} pages");
            return 1;
        }
    }
}
